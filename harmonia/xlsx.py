"""Read one sheet of an Excel file with the standard library: an .xlsx is a zip of XML files.

Numbers and dates come out as numbers and dates, everything else as text, and every row with its number in the
sheet. Formulas give the value Excel saved with them."""

from __future__ import annotations

import io
import posixpath
import re
import zipfile
import zlib
from datetime import date, datetime, timedelta
from xml.parsers import expat

MAX_XML = 400 * 1024 * 1024      # unpacked size of one part: a small zip can hide gigabytes
MAX_CELLS = 20_000_000
MAX_COLUMNS = 16_384             # Excel's own limits
MAX_ROWS = 1_048_576
DATE_FORMATS = {14, 15, 16, 17, 22, 27, 28, 29, 30, 31, 36, 50, 51, 52, 53, 54, 57, 58}
RELATION = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
STRICT = "http://purl.oclc.org/ooxml/officeDocument/relationships"


class XlsxError(ValueError):
    pass


def is_xlsx(raw: bytes) -> bool:
    return raw[:4] == b"PK\x03\x04"


def is_old_excel(raw: bytes) -> bool:
    return raw[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"     # .xls, and .xlsx with a password


def _parse(book: zipfile.ZipFile, name: str, start, end=None, text=None) -> None:
    """Stream one XML part. A document type is refused: Excel never writes one, entity bombs need one."""
    def refuse(*_):
        raise XlsxError("the Excel file contains a document type, which Excel never writes")
    p = expat.ParserCreate(namespace_separator=" ")
    p.buffer_text = True
    p.StartDoctypeDeclHandler = refuse
    p.StartElementHandler = lambda tag, a: start(tag.rpartition(" ")[2], a)
    if end:
        p.EndElementHandler = lambda tag: end(tag.rpartition(" ")[2])
    if text:
        p.CharacterDataHandler = text
    size = 0
    try:
        with book.open(name) as f:
            while chunk := f.read(1 << 18):
                size += len(chunk)
                if size > MAX_XML:
                    raise XlsxError("the Excel file is too large when unpacked")
                p.Parse(chunk, False)
            p.Parse(b"", True)
    except KeyError:
        raise XlsxError(f"the Excel file has no {name}") from None
    except XlsxError:
        raise
    except (ValueError, OverflowError, expat.ExpatError, zipfile.BadZipFile, zlib.error, RuntimeError, NotImplementedError, EOFError, OSError) as exc:
        raise XlsxError(f"cannot read the Excel file: {exc}") from None


def _relations(book: zipfile.ZipFile, part: str) -> dict:
    folder, name = posixpath.split(part)
    found = {}

    def start(tag, a):
        if tag == "Relationship":
            target = a.get("Target", "")
            path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
            found[a.get("Id")] = (a.get("Type", "").rpartition("/")[2], path)
    _parse(book, f"{folder}/_rels/{name}.rels".lstrip("/"), start)
    return found


def _shared(book: zipfile.ZipFile, name: str) -> list[str]:
    out: list[str] = []
    now: list[str] = []
    state = {"t": False, "phonetic": False}

    def start(tag, _a):
        if tag == "si":
            now.clear()
        elif tag == "rPh":
            state["phonetic"] = True          # reading hints over Japanese text, not part of it
        elif tag == "t":
            state["t"] = not state["phonetic"]

    def end(tag):
        if tag == "si":
            out.append("".join(now))
        elif tag == "rPh":
            state["phonetic"] = False
        elif tag == "t":
            state["t"] = False
    _parse(book, name, start, end, lambda s: now.append(s) if state["t"] else None)
    return out


def is_date_format(code: str) -> bool:
    """yyyy-mm-dd, dd.mm.yyyy hh:mm: a date. h:mm, 0.00 "days", [Red]0: not."""
    bare = re.sub(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]', "", code.split(";")[0]).lower()
    return bool(re.search(r"[yd]", bare)) and "general" not in bare


def _date_styles(book: zipfile.ZipFile, name: str) -> set[int]:
    """Numbers of the cell styles that show a date: Excel keeps dates as plain day counts."""
    own: dict[int, bool] = {}
    styles: set[int] = set()
    at = {"cells": False, "n": 0}

    def start(tag, a):
        if tag == "numFmt":
            own[int(a.get("numFmtId", 0))] = is_date_format(a.get("formatCode", ""))
        elif tag == "cellXfs":
            at["cells"] = True
        elif tag == "xf" and at["cells"]:
            fmt = int(a.get("numFmtId", 0))
            if own.get(fmt, fmt in DATE_FORMATS):
                styles.add(at["n"])
            at["n"] += 1

    def end(tag):
        if tag == "cellXfs":
            at["cells"] = False
    _parse(book, name, start, end)
    return styles


def _column(ref: str) -> int:
    n = 0
    for c in ref:
        if not "A" <= c <= "Z":
            break
        n = n * 26 + ord(c) - 64
    return n - 1


def _number(text: str, is_date: bool, base: datetime) -> str | int | float | date:
    try:
        value = float(text)
    except ValueError:
        return text
    if is_date and 0 <= value < 2_958_466:             # up to 9999-12-31
        # Excel counts a 29 February 1900 that never was; days before it are one off
        moment = base + timedelta(days=value + (value < 60 and base.year == 1899))
        moment = (moment + timedelta(milliseconds=500)).replace(microsecond=0)
        return moment if value % 1 else moment.date()
    if value != value or abs(value) >= 1e15:
        return text
    return int(value) if value == int(value) else value


def read(raw: bytes, wanted: str = "") -> tuple[list[tuple[int, list]], str, list[str]]:
    """(rows, the sheet's name, names of all visible sheets). Without `wanted`: the first visible sheet with cells."""
    try:
        book = zipfile.ZipFile(io.BytesIO(raw))
    except (zipfile.BadZipFile, ValueError, NotImplementedError) as exc:
        raise XlsxError(f"cannot read the Excel file: {exc}") from None
    with book:
        if any(i.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED) for i in book.infolist()):
            raise XlsxError("the Excel file is packed in a way Excel never uses")
        main = next((path for kind, path in _relations(book, "").values() if kind == "officeDocument"), "xl/workbook.xml")
        sheets: list[tuple[str, str]] = []
        base = [datetime(1899, 12, 30)]
        parts = _relations(book, main)

        def start(tag, a):
            if tag == "workbookPr" and a.get("date1904") in ("1", "true"):
                base[0] = datetime(1904, 1, 1)
            elif tag == "sheet" and a.get("state", "visible") == "visible":
                kind, path = parts.get(a.get(f"{RELATION} id") or a.get(f"{STRICT} id"), ("", ""))
                if kind == "worksheet":              # a chart sheet has no cells
                    sheets.append((a.get("name", ""), path))
        _parse(book, main, start)
        if not sheets:
            raise XlsxError("the Excel file has no visible sheet")
        names = [n for n, _ in sheets]
        if wanted:
            sheets = [s for s in sheets if s[0].casefold() == wanted.casefold()]
            if not sheets:
                raise XlsxError(f"no sheet called {wanted!r}; there are: " + ", ".join(names))
        by_kind = {kind: path for kind, path in parts.values()}
        shared = _shared(book, by_kind["sharedStrings"]) if "sharedStrings" in by_kind else []
        dates = _date_styles(book, by_kind["styles"]) if "styles" in by_kind else set()
        rows: list[tuple[int, list]] = []
        for name, path in sheets:
            rows = _sheet(book, path, shared, dates, base[0])
            if rows:
                return rows, name, names
    return rows, sheets[0][0], names


def _sheet(book: zipfile.ZipFile, path: str, shared: list[str], dates: set[int], base: datetime) -> list[tuple[int, list]]:
    rows: list[tuple[int, list]] = []
    row: dict[int, object] = {}
    cell = {"kind": "n", "style": 0, "column": -1, "take": False}
    text: list[str] = []
    count, at = [0], [0]

    def start(tag, a):
        if tag == "row":
            row.clear()
            cell["column"] = -1
            at[0] = int(a["r"]) if "r" in a else at[0] + 1
        elif tag == "c":
            ref = a.get("r", "")
            cell["column"] = _column(ref) if ref else cell["column"] + 1      # the address may be left out
            cell["kind"], cell["style"] = a.get("t", "n"), int(a.get("s", 0))
            text.clear()
        elif tag == "v" or tag == "t" and cell["kind"] == "inlineStr":
            cell["take"] = True

    def end(tag):
        if tag in ("v", "t"):
            cell["take"] = False
        elif tag == "c" and text:
            value, kind = "".join(text), cell["kind"]
            if kind == "s":
                n = int(value) if value.isdecimal() else len(shared)
                value = shared[n] if n < len(shared) else ""
            elif kind == "b":
                value = "TRUE" if value == "1" else "FALSE"
            elif kind == "e":
                value = ""                                # #DIV/0! and friends: nothing to count
            elif kind == "n":
                value = _number(value, cell["style"] in dates, base)
            if not 0 <= cell["column"] < MAX_COLUMNS:
                raise XlsxError("a cell of the Excel file is outside the sheet")
            row[cell["column"]] = value
        elif tag == "row" and any(str(v).strip() for v in row.values()):
            width = max(row) + 1
            count[0] += width
            if count[0] > MAX_CELLS or len(rows) >= MAX_ROWS:
                raise XlsxError("the sheet has too many cells")
            rows.append((at[0], [row.get(i, "") for i in range(width)]))
    _parse(book, path, start, end, lambda s: text.append(s) if cell["take"] else None)
    return trim(rows)


def trim(rows: list[tuple[int, list]]) -> list[tuple[int, list]]:
    """Drop a title above the table and empty columns around it: the header is the first row that is about as wide as the data."""
    if not rows:
        return rows
    filled = [sum(bool(str(c).strip()) for c in r) for _, r in rows[:200]]
    usual = sorted(filled)[len(filled) // 2]
    first = next((i for i, n in enumerate(filled) if n >= max(2, usual * 0.6)), 0) if usual > 1 else 0
    rows = rows[first:]
    used = sorted({i for _, r in rows for i, c in enumerate(r) if str(c).strip()})
    left, right = used[0], used[-1] + 1
    return [(n, (r + [""] * (right - len(r)))[left:right]) for n, r in rows]
