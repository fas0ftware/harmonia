"""Write the result: a real Excel file with one or more sheets, or a CSV. No package is needed."""

from __future__ import annotations

import csv
import io
import os
import re
import tempfile
import zipfile
from datetime import date, datetime
from html import escape
from pathlib import Path

FORMATS = (".csv", ".xlsx")
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACK = "http://schemas.openxmlformats.org/package/2006"
MAX_CELL, MAX_ROWS = 32767, 1_048_576          # what Excel accepts
DAY_ONE = datetime(1899, 12, 30)


def to_csv(columns: list, rows: list) -> bytes:
    out = io.StringIO()
    w = csv.writer(out)

    def safe(v):
        # a cell that starts with = + - @ would run as a formula in a spreadsheet; a phone number does no harm
        risky = isinstance(v, str) and v[:1] in ("=", "+", "-", "@", "\t", "\r") and not re.fullmatch(r"[+-][\d ()]*", v)
        return "'" + v if risky else v
    w.writerow([safe(c) for c in columns])
    w.writerows([safe(r.get(c)) for c in columns] for r in rows)
    return out.getvalue().encode("utf-8-sig")          # the mark tells Excel that it is UTF-8


def _column(n: int) -> str:
    name = ""
    while n:
        n, rest = divmod(n - 1, 26)
        name = chr(65 + rest) + name
    return name


def _cell(ref: str, v, style: str = "") -> str:
    if v is None:
        return ""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return f'<c r="{ref}"{style}><v>{v!r}</v></c>'
    if isinstance(v, date):
        moment = v if isinstance(v, datetime) else datetime(v.year, v.month, v.day)
        days = (moment - DAY_ONE).total_seconds() / 86400
        if days >= 61:                                          # Excel counts the days before March 1900 wrongly
            return f'<c r="{ref}" s="{3 if isinstance(v, datetime) else 2}"><v>{days!r}</v></c>'
        v = v.isoformat()
    text = re.sub("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", "", str(v))[:MAX_CELL]
    return f'<c r="{ref}" t="inlineStr"{style}><is><t xml:space="preserve">{escape(text)}</t></is></c>'


def _sheet(columns: list, rows: list) -> str:
    wide = []
    for c in columns:
        size = max([len(str(c)), *(len(str(r[c])) for r in rows[:500] if r.get(c) is not None)])
        wide.append(min(max(size + 2, 8), 60))
    cols = "".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate(wide, 1))
    lines = ["<row r=\"1\">" + "".join(_cell(f"{_column(i)}1", str(c), ' s="1"') for i, c in enumerate(columns, 1)) + "</row>"]
    for n, r in enumerate(rows, 2):
        lines.append(f'<row r="{n}">' + "".join(_cell(f"{_column(i)}{n}", r.get(c)) for i, c in enumerate(columns, 1)) + "</row>")
    area = f"A1:{_column(len(columns))}{len(rows) + 1}"
    return (f'{HEAD}<worksheet xmlns="{MAIN}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" '
            f'state="frozen"/></sheetView></sheetViews><cols>{cols}</cols><sheetData>{"".join(lines)}</sheetData><autoFilter ref="{area}"/></worksheet>')


def to_xlsx(sheets: list[tuple[str, list, list]]) -> bytes:
    """sheets: (name, columns, rows). The first row is bold, stays in view and has filters."""
    out = io.BytesIO()
    numbers = range(1, len(sheets) + 1)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        kinds = "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                        for i in numbers)
        z.writestr("[Content_Types].xml", f'{HEAD}<Types xmlns="{PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" '
                   'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" '
                   f'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>{kinds}</Types>')
        z.writestr("_rels/.rels", f'{HEAD}<Relationships xmlns="{PACK}/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        titles = [escape(re.sub(r"[\[\]:*?/\\]", " ", name)[:31]) for name, _, _ in sheets]
        names = "".join(f'<sheet name="{title}" sheetId="{i}" r:id="rId{i}"/>' for i, title in zip(numbers, titles))
        z.writestr("xl/workbook.xml", f'{HEAD}<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets>{names}</sheets></workbook>')
        links = "".join(f'<Relationship Id="rId{i}" Type="{RELS}/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in numbers)
        z.writestr("xl/_rels/workbook.xml.rels", f'{HEAD}<Relationships xmlns="{PACK}/relationships">{links}'
                   f'<Relationship Id="rId{len(sheets) + 1}" Type="{RELS}/styles" Target="styles.xml"/></Relationships>')
        z.writestr("xl/styles.xml", f'{HEAD}<styleSheet xmlns="{MAIN}"><numFmts count="2"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/><numFmt numFmtId="165" formatCode="yyyy\\-mm\\-dd\\ hh:mm"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
                   '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders>'
                   '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf xfId="0"/><xf xfId="0" fontId="1" applyFont="1"/><xf xfId="0" numFmtId="164" applyNumberFormat="1"/><xf xfId="0" numFmtId="165" applyNumberFormat="1"/></cellXfs></styleSheet>')
        for i, (_, columns, rows) in zip(numbers, sheets):
            z.writestr(f"xl/worksheets/sheet{i}.xml", _sheet(columns, rows))
    return out.getvalue()


def pack(path: Path, sheets: list[tuple[str, list, list]]) -> bytes:
    """A CSV holds only the first sheet."""
    if path.suffix.lower() == ".csv":
        return to_csv(*sheets[0][1:])
    if any(len(rows) >= MAX_ROWS for _, _, rows in sheets):
        raise ValueError("more rows than an Excel sheet can hold; write a .csv instead")
    return to_xlsx(sheets)


def write(path: Path, data: bytes) -> None:
    """All or nothing: a crash never leaves half a file where a good one was."""
    mode = path.stat().st_mode & 0o777 if path.exists() else 0o666 & ~_umask()
    fd, name = tempfile.mkstemp(dir=path.parent, prefix=path.name + ".")
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
        os.chmod(name, mode)
        os.replace(name, path)
    except BaseException:
        os.unlink(name)
        raise


def _umask() -> int:
    old = os.umask(0o022)
    os.umask(old)
    return old
