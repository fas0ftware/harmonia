"""python -m harmonia join FILES -o all.xlsx | compare OLD NEW --key NAME | look FILES | demo FOLDER"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from . import __version__, demo, join, out, table
from .table import KINDS, Table, TableError


def clean(text) -> str:
    """Text from a file, safe to print: no control characters that could steer the terminal."""
    return "".join(c if c.isprintable() else " " for c in str(text))


def count(n: int, one: str = "row", many: str = "") -> str:
    return f"{n} {one if n == 1 else many or one + 's'}"


def gather(given: list[Path], output: Path | None) -> list[Path]:
    """The files, and those in the given folders by name (2 before 10). The result of an earlier run is not read again."""
    files: list[Path] = []
    target = output.resolve() if output else None
    for p in given:
        if p.is_dir():
            inside = [x for x in p.iterdir() if x.is_file() and x.suffix.lower() in KINDS and not x.name.startswith((".", "~$")) and x.resolve() != target]
            files += sorted(inside, key=lambda x: [(0, int(s), "") if s.isdecimal() else (1, 0, s) for s in re.split(r"(\d+)", x.name.casefold())])
        elif target and p.resolve() == target:
            raise TableError(f"{p} is one of the files to read; choose another name for the result")
        else:
            files.append(p)
    once = list({p.resolve(): p for p in files}.values())
    if not once:
        raise TableError("there is no .xlsx or .csv file here")
    return once


def read(files: list[Path], a) -> tuple[list[Table], list[str]]:
    tables, problems = [], []
    order = {"dmy": False, "mdy": True}.get(a.dates or "")
    for p in files:
        try:
            tables += table.load(p, a.all_sheets, a.decimal or "", order, a.keep_totals)
        except (TableError, OSError) as exc:
            problems.append(f"{p.name}: {exc.strerror if isinstance(exc, OSError) and exc.strerror else exc}")
    names = [t.name for t in tables]
    for i, t in enumerate(tables):                      # two folders with a list.csv in each
        if names.count(t.name) > 1:
            t.name = f"{t.name} ({names[:i + 1].count(t.name)})"
    return tables, problems


def tell(tables: list[Table]) -> None:
    for t in tables:
        for n in t.notes:
            print(clean(f"  {t.name}: {n}"))


def one_way(tables: list[Table], a) -> None:
    for where, n, first in join.phones(tables, a.phones, a.same):
        print(clean(f"  {where}: {count(n, 'value')} kept as typed, not surely a phone number, such as {str(first)[:50]}"))


def run_join(a) -> int:
    tables, problems = read(gather(a.files, a.output), a)
    if not tables:
        raise TableError("; ".join(problems))
    one_way(tables, a)
    j = join.join(tables, a.key, a.same, a.last_wins, a.unique)
    cols, rows = list(j.columns), j.rows
    if not a.no_source:
        name = join.SOURCE if join.SOURCE not in cols else "Source (file: row)"
        cols.append(name)
        rows = [r | {name: s} for r, s in zip(rows, j.sources)]
    files = [{"file": n, "rows": k, "columns it does not have": ", ".join(missing) or None} for n, k, missing in j.counts]
    files += [{"file": p.partition(": ")[0], "columns it does not have": "NOT READ: " + p.partition(": ")[2]} for p in problems]
    sheets = [("Rows", cols, rows)]
    if j.conflicts:
        sheets.append(("Conflicts", [join.label(a.key and join.find(j.columns, a.key, join.names(a.same))), *join.CONFLICT], j.conflicts))
    sheets.append(("Files", ["file", "rows", "columns it does not have"], files))
    out.write(a.output, out.pack(a.output, sheets))

    print(f"{count(len(j.counts), 'table')}, {count(sum(n for _, n, _ in j.counts))} -> {count(len(rows))}, {count(len(j.columns), 'column')}")
    if j.merged:
        print(f"  {count(j.merged)} had a key that came before and went into that row")
    if j.no_key:
        print(f"  {count(j.no_key)} without a key kept as is")
    if j.dropped:
        print(f"  {count(j.dropped)} left out, being there already")
    elif j.twice:
        print(f"  {count(j.twice)} there already, the same in every column; --unique leaves them out")
    for name, column in j.keyless:
        print(clean(f"  ! {name} has no column {a.key!r}, so none of its rows was matched" + (f'; --same "{a.key}={column}"?' if column else "")))
    tell(tables)
    for x, y in j.hints[:8]:
        print(clean(f'  one column with two names? --same "{x}={y}"'))
    for c in j.conflicts[:8]:
        print(clean(f"  ! {next(iter(c.values()))}, {c['column']}: {c['kept']} ({c['from']}), but {c['not kept']} ({c['it was in']})"))
    if j.conflicts:
        where = "see the sheet Conflicts" if a.output.suffix.lower() == ".xlsx" else "write an .xlsx to have them in a sheet"
        print(f"  ! {count(len(j.conflicts), 'value does not agree', 'values do not agree')}; {where}")
    for p in problems:
        print(clean(f"  ! NOT READ: {p}"))
    print(f"-> {a.output}")
    return 3 if problems or j.conflicts or j.keyless else 0


def run_compare(a) -> int:
    tables, problems = read([a.old, a.new], a)
    if problems or len(tables) != 2:
        raise TableError("; ".join(problems) or "compare takes two tables; without --all-sheets")
    one_way(tables, a)
    d = join.compare(tables[0], tables[1], a.key, a.same)
    tell(tables)
    for n in d.notes:
        print(clean(f"  {n}"))
    print(f"{d.new} new, {d.gone} gone, {d.changed} changed")
    for c in d.changes[:20]:
        who = list(c.values())[1]
        print(clean(f"  {c['change']:<8}{who}" + (f"  {c['column']}: {c['before']} -> {c['now']}" if c["change"] == "changed" else "")))
    if len(d.changes) > 20:
        print(f"  and {len(d.changes) - 20} more lines" + ("" if a.output else "; -o changes.xlsx writes them all"))
    if a.output:
        if a.output.resolve() in (a.old.resolve(), a.new.resolve()):
            raise TableError(f"{a.output} is one of the files to read; choose another name for the result")
        cols = list(dict.fromkeys(["change", *(k for c in d.changes for k in list(c)[1:2]), "column", "before", "now", *(k for c in d.changes for k in c)]))
        out.write(a.output, out.pack(a.output, [("Changes", cols, d.changes)]))
        print(f"-> {a.output}")
    return 0


def run_look(a) -> int:
    """What is in the files, before anything is joined."""
    tables, problems = read(gather(a.files, None), a)
    for t in tables:
        print(clean(f"{t.name}: {len(t.rows)} rows"))
        for i, h in enumerate(t.headings):
            values = [r[i] for _, r in t.rows if r[i] is not None]
            print(clean(f"    {h}: {len(values)} filled" + (f", such as {str(values[0])[:50]}" if values else "")))
    tell(tables)
    for p in problems:
        print(clean(f"! NOT READ: {p}"))
    return 3 if problems else 0


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="harmonia", description="Many Excel and CSV files into one clean table")
    p.add_argument("--version", action="version", version=f"harmonia {__version__}")
    sub = p.add_subparsers(dest="cmd", required=True)
    j = sub.add_parser("join", help="put files or folders of files into one table")
    j.add_argument("files", type=Path, nargs="+")
    j.add_argument("-o", "--output", type=Path, required=True, help="a .xlsx or .csv file")
    j.add_argument("--key", default="", metavar="COLUMN", help="rows with the same value here become one, such as Phone")
    j.add_argument("--last-wins", action="store_true", help="when values do not agree keep the one from the later file (default: the earlier)")
    j.add_argument("--unique", action="store_true", help="leave out rows that are the same in every column")
    j.add_argument("--no-source", action="store_true", help="without the column that says which file and row it came from")
    c = sub.add_parser("compare", help="what is new, gone or changed between two lists")
    c.add_argument("old", type=Path)
    c.add_argument("new", type=Path)
    c.add_argument("--key", required=True, metavar="COLUMN", help="the column that tells rows apart")
    c.add_argument("-o", "--output", type=Path, help="a .xlsx or .csv file with every change")
    k = sub.add_parser("look", help="show what is in the files")
    k.add_argument("files", type=Path, nargs="+")
    for x in (j, c):
        x.add_argument("--same", action="append", default=[], metavar="A=B=C", help="headings that mean the same column; may be repeated")
        x.add_argument("--phones", action="append", default=[], metavar="COLUMN", help="write the Turkish phone numbers in this column in one way, +90 555 000 11 22")
    for x in (j, c, k):
        x.add_argument("--all-sheets", action="store_true", help="every sheet of an Excel file, not only the first")
        x.add_argument("--decimal", choices=[",", "."], help="the decimal sign, when 1.299 can be read in two ways")
        x.add_argument("--dates", choices=["dmy", "mdy"], help="the order in dates such as 03/04/2026")
        x.add_argument("--keep-totals", action="store_true", help="keep a last row that begins with Total or Toplam")
    d = sub.add_parser("demo", help="make a folder with made-up, untidy lists")
    d.add_argument("folder", type=Path)
    a = p.parse_args(argv)
    if getattr(a, "output", None) and a.output.suffix.lower() not in out.FORMATS:
        p.error("the result is a .xlsx or .csv file")
    try:
        if a.cmd == "demo":
            demo.make(a.folder)
            print(f'made. Now:\n    python3 -m harmonia join {a.folder} -o all.xlsx --key Phone --phones Phone --same "Phone=Tel"')
            return 0
        return {"join": run_join, "compare": run_compare, "look": run_look}[a.cmd](a)
    except (TableError, OSError, ValueError) as exc:
        print(f"harmonia: {clean(exc)}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
