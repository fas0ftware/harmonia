"""One file as a table: its headings, and rows that know where they came from."""

from __future__ import annotations

import csv
import io
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

from . import xlsx

KINDS = (".xlsx", ".xlsm", ".csv", ".tsv", ".txt")
MAX_BYTES = 200 * 1024 * 1024
BLANK = {"-", "n/a", "na", "null", "none", "nan", "yok"}         # kept as they are, but they say nothing about a column
TOTAL = {"toplam", "geneltoplam", "aratoplam", "total", "grandtotal", "subtotal", "sum"}
DATE = re.compile(r"(\d{1,4})([-./])(\d{1,2})\2(\d{4}|\d{1,2})")
CODE = re.compile(r"[+-]?0\d+|\+\d{7,}|\d{10,}")                    # phones, barcodes and identity numbers are not amounts


class TableError(ValueError):
    pass


@dataclass
class Table:
    name: str
    headings: list[str]
    rows: list[tuple[int, list]]                    # (row in the file, cells)
    notes: list[str] = field(default_factory=list)


def fold(text: str) -> str:
    """"Müşteri Adı", "MUSTERI_ADI" and "musteri  adi" are one heading."""
    text = unicodedata.normalize("NFKD", text.replace("ı", "i").casefold())
    return "".join(c for c in text if c.isalnum()) or " ".join(text.split())


def decode(raw: bytes) -> str:
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16", "replace")
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        return raw.decode("cp1254", "replace")      # what Excel writes on a Turkish Windows


def delimiter(text: str) -> str:
    """The separator that cuts the first lines into the same number of cells, and the most of them."""
    head = "\n".join(text.splitlines()[:30])
    best, best_score = ",", (0.0, 0)
    for d in ",;\t|":
        sizes = [len(r) for r in csv.reader(io.StringIO(head), delimiter=d) if r]
        if not sizes or sizes[0] < 2:
            continue
        score = (sum(n == sizes[0] for n in sizes) / len(sizes), sizes[0])
        if score > best_score:
            best, best_score = d, score
    return best


def csv_rows(raw: bytes) -> list[tuple[int, list]]:
    text = decode(raw)
    if "\0" in text:
        raise TableError("this is neither a CSV nor an .xlsx file")
    out, before = [], 0
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter(text))
    try:
        for r in reader:
            if any(c.strip() for c in r):
                out.append((before + 1, r))
            before = reader.line_num
    except csv.Error as exc:
        raise TableError(f"cannot read the CSV: {exc}") from None
    return xlsx.trim(out)


def load(path: Path, every_sheet: bool = False, decimal: str = "", month_first: bool | None = None, totals: bool = False) -> list[Table]:
    if path.stat().st_size > MAX_BYTES:
        raise TableError("the file is larger than 200 MB")
    raw = path.read_bytes()
    if xlsx.is_old_excel(raw):
        raise TableError("an old .xls file or one with a password: open it in Excel and save it as .xlsx without a password")
    if not xlsx.is_xlsx(raw):
        return [make(path.name, csv_rows(raw), decimal, month_first, totals)]
    try:
        rows, first, names = xlsx.read(raw)
        if not every_sheet or len(names) == 1:
            t = make(path.name, rows, decimal, month_first, totals)
            if len(names) > 1:
                t.notes.append(f"only the sheet {first!r} was read; {len(names) - 1} more with --all-sheets")
            return [t]
        sheets = [(n, xlsx.read(raw, n)[0]) for n in names]
    except xlsx.XlsxError as exc:
        raise TableError(str(exc)) from None
    return [make(f"{path.name} / {n}", r, decimal, month_first, totals) for n, r in sheets if len(r) > 1]


def make(name: str, rows: list[tuple[int, list]], decimal: str = "", month_first: bool | None = None, totals: bool = False) -> Table:
    if len(rows) < 2:
        raise TableError("a row of headings and at least one row of data are needed")
    width = max(len(r) for _, r in rows)
    head = [str(c) for c in rows[0][1]] + [""] * (width - len(rows[0][1]))
    headings: list[str] = []
    for i, cell in enumerate(head, 1):
        text = " ".join("".join(c if c.isprintable() else " " for c in cell).split())[:200] or f"column {i}"
        base, n, taken = text, 2, {fold(h) for h in headings}
        while fold(text) in taken:
            text, n = f"{base} ({n})", n + 1
        headings.append(text)
    body = [(n, [clean(c) for c in r] + [None] * (width - len(r))) for n, r in rows[1:]]
    t = Table(name, headings, body)
    again = [clean(c) for c in head]
    if any(r == again for _, r in body):
        t.rows = [x for x in body if x[1] != again]
        t.notes.append(f"{len(body) - len(t.rows)} repeated rows of headings left out")
    if t.rows and not totals:
        n, last = t.rows[-1]
        text = next((c for c in last if c is not None), None)
        if isinstance(text, str) and fold(text) in TOTAL:
            t.rows.pop()
            t.notes.append(f"row {n} is a total and was left out (--keep-totals keeps it)")
    if not t.rows:
        raise TableError("it has headings but no rows")
    for i, h in enumerate(headings):
        cells = [r[i] for _, r in t.rows]
        new, note = typed(cells, decimal, month_first)
        if note:
            t.notes.append(f"{h}: {note}")
        for (_, r), v in zip(t.rows, new):
            r[i] = v
    return t


def clean(v):
    if not isinstance(v, str):
        return v
    v = v.replace("\u00a0", " ").strip()
    return v or None


def typed(cells: list, decimal: str = "", month_first: bool | None = None) -> tuple[list, str]:
    """Texts become numbers or dates only when the whole column agrees; what can be read in two ways stays text, and is told."""
    texts = [c for c in cells if isinstance(c, str) and c.lower() not in BLANK]
    if not texts:
        return cells, ""
    for reader, choice in ((numbers, decimal), (dates, month_first)):
        found, note = reader(texts, choice)
        if note:
            return cells, note
        if found:
            it = iter(found)
            return [next(it) if isinstance(c, str) and c.lower() not in BLANK else c for c in cells], ""
    return cells, ""


def numbers(texts: list[str], decimal: str = "") -> tuple[list, str]:
    if any(CODE.fullmatch(c) or not re.fullmatch(r"[+-]?[\d.,]*\d", c) or len(c) > 30 for c in texts):
        return [], ""
    votes, unsure = set(), ""
    for c in texts:
        seps = re.findall(r"[.,]", c)
        if len(set(seps)) == 2:
            votes.add(seps[-1])
        elif len(seps) > 1:
            votes.add("," if seps[0] == "." else ".")
        elif seps and not re.fullmatch(r"[+-]?[1-9]\d{0,2}[.,]\d{3}", c):
            votes.add(seps[0])
        elif seps:
            unsure = c
    decimal = decimal or (votes.pop() if len(votes) == 1 else "")
    if not decimal:
        if votes:
            return [], ""                           # 1.5 and 1,5 in one column: a text
        if unsure:
            return [], f"{unsure} can be read in two ways, so the column stays text; say --decimal , or --decimal ."
        decimal = "."
    other = "." if decimal == "," else ","
    shape = re.compile(rf"[+-]?(?:\d+|\d{{1,3}}(?:{re.escape(other)}\d{{3}})+)?(?:{re.escape(decimal)}\d+)?")
    if not all(shape.fullmatch(c) for c in texts):
        return [], ""
    out: list[int | float] = []
    for c in texts:
        v = float(c.replace(other, "").replace(decimal, "."))
        if abs(v) >= 1e15:
            return [], ""
        out.append(int(v) if v == int(v) else v)
    return out, ""


def dates(texts: list[str], month_first: bool | None = None) -> tuple[list, str]:
    parts = [DATE.fullmatch(c) for c in texts]
    if not all(parts) or any(len(p[1]) == 3 or (len(p[1]) < 4 and p[2] == "-" and len(p[4]) < 4) for p in parts if p):
        return [], ""
    short = [(int(p[1]), int(p[3])) for p in parts if p and len(p[1]) <= 2]
    if short and month_first is None:
        day, month = any(a > 12 for a, _ in short), any(b > 12 for _, b in short)
        if not day and not month and any(p[2] == "/" for p in parts if p):
            return [], f"{texts[0]} can be read in two ways, so the column stays text; say --dates dmy or --dates mdy"
        month_first = month and not day
    try:
        out = []
        for p in parts:
            a, b, c = int(p[1]), int(p[3]), int(p[4])           # type: ignore[index]
            if a > 999:
                out.append(date(a, b, c))
            else:
                out.append(date(c + 2000 if c < 100 else c, *((a, b) if month_first else (b, a))))
        return out, ""
    except ValueError:
        return [], ""


def same(v) -> str:
    """What a value is compared by: capitals and spaces make no difference, and 5 is 5 as a text too."""
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.isoformat(" ")
    if isinstance(v, float):
        return f"{v:.10g}"
    if isinstance(v, (int, date)):
        return str(v)
    text = unicodedata.normalize("NFKC", str(v)).replace("İ", "i").replace("I", "i").replace("ı", "i").casefold()
    return " ".join(text.split())


def key_of(v) -> str:
    """Like same(), and a phone number is one number however it is written: +90 555 000 11 22, 0555-0001122, 5550001122."""
    text = same(v)
    if re.fullmatch(r"\+?[\d ()/-]{7,}", text) and not DATE.fullmatch(text):
        digits = re.sub(r"\D", "", text)
        return digits[-10:] if re.fullmatch(r"(?:0|90|0090)5\d{9}", digits) else digits
    return text


def phone(v) -> str | None:
    """A Turkish number as +90 555 000 11 22, one from abroad as it is, and None for what cannot be told to be a phone number."""
    text = str(v).strip() if isinstance(v, (str, int)) else ""
    if not re.fullmatch(r"\+?[\d ().\-/]{7,}", text) or DATE.fullmatch(text):
        return None
    digits = re.sub(r"\D", "", text)
    if text[0] == "+" and not digits.startswith("90"):
        return text if len(digits) <= 15 else None
    # without 0 or 90 only a mobile number is sure: 2120001122 may be a number from anywhere
    m = re.fullmatch(r"(?:(?:0090|90|0)([2-58]\d{9})|(5\d{9}))", digits)
    n = (m[1] or m[2]) if m else ""
    return f"+90 {n[:3]} {n[3:6]} {n[6:8]} {n[8:]}" if n else None
