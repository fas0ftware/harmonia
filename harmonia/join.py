"""Tables into one: columns by their headings, rows by a key. What does not agree is written down, not hidden."""

from __future__ import annotations

from dataclasses import dataclass, field
from difflib import SequenceMatcher

from .table import Table, TableError, fold, key_of, phone, same

SOURCE = "Source"
CONFLICT = ["column", "kept", "from", "not kept", "it was in"]
CHANGE = ["change", "column", "before", "now"]


@dataclass
class Joined:
    columns: list[str]
    rows: list[dict]
    sources: list[str]
    conflicts: list[dict] = field(default_factory=list)
    merged: int = 0                 # rows that went into an earlier one with the same key
    twice: int = 0                  # rows that are the same in every column
    dropped: int = 0                # of these, how many were left out
    no_key: int = 0
    counts: list[tuple[str, int, list[str]]] = field(default_factory=list)      # table, rows, headings it does not have
    hints: list[tuple[str, str]] = field(default_factory=list)
    keyless: list[tuple[str, str]] = field(default_factory=list)      # tables without the key column, and the column that seems to be it


def names(same_as: list[str]) -> dict[str, str]:
    """"Phone=Tel=GSM": all of these are the column Phone."""
    out: dict[str, str] = {}
    for text in same_as:
        parts = [p.strip() for p in text.split("=")]
        if len(parts) < 2 or not all(parts):
            raise TableError(f'--same {text!r}: write it like "Phone=Tel=GSM"')
        for p in parts:
            if out.setdefault(fold(p), parts[0]) != parts[0]:
                raise TableError(f"--same: {p!r} is given to two columns")
    return out


def label(key: str) -> str:
    """The key's heading in the lists of conflicts and changes, which have columns of their own."""
    return f"{key} (key)" if key in CONFLICT + CHANGE else key


def columns(tables: list[Table], same_as: dict[str, str]) -> tuple[list[str], list[list[str]]]:
    """The columns of the result, and for each table the column that each of its headings goes to."""
    order: dict[str, str] = {}
    places = []
    for t in tables:
        mine: list[str] = []
        for h in t.headings:
            name = same_as.get(fold(h), h)
            name = order.setdefault(fold(name), name)
            if name in mine:
                raise TableError(f"{t.name}: two of its columns would both be {name!r}")
            mine.append(name)
        places.append(mine)
    return list(order.values()), places


def alike(tables: list[Table], cols: list[str], places: list[list[str]]) -> list[tuple[str, str]]:
    """Headings that are never in one file together and look alike: perhaps one column with two names."""
    out = []
    for i, a in enumerate(cols):
        for b in cols[i + 1:]:
            if any(a in p and b in p for p in places):
                continue
            x, y = sorted((fold(a), fold(b)), key=len)
            if (len(x) >= 3 and y.startswith(x)) or SequenceMatcher(None, x, y).ratio() >= 0.75:
                out.append((a, b))
    return out


def find(cols: list[str], wanted: str, same_as: dict[str, str]) -> str:
    target = fold(same_as.get(fold(wanted), wanted))
    for c in cols:
        if fold(c) == target:
            return c
    raise TableError(f"there is no column {wanted!r}; there are: " + ", ".join(cols))


def phones(tables: list[Table], wanted: list[str], same_as: list[str] | None = None) -> list[tuple[str, int, object]]:
    """Write the phone numbers of these columns in one way. What is not surely one stays: (table: column, how many, the first)."""
    called = names(same_as or [])
    cols, places = columns(tables, called)
    out = []
    for name in dict.fromkeys(find(cols, w, called) for w in wanted):
        for t, place in zip(tables, places):
            if name not in place:
                continue
            i, odd = place.index(name), []
            for _, cells in t.rows:
                if cells[i] is not None:
                    new = phone(cells[i])
                    if new is None:
                        odd.append(cells[i])
                    else:
                        cells[i] = new
            if odd:
                out.append((f"{t.name}: {t.headings[i]}", len(odd), odd[0]))
    return out


def join(tables: list[Table], key: str = "", same_as: list[str] | None = None, last_wins: bool = False, unique: bool = False) -> Joined:
    called = names(same_as or [])
    cols, places = columns(tables, called)
    key = find(cols, key, called) if key else ""
    out = Joined(cols, [], [], hints=alike(tables, cols, places))
    if key:
        out.keyless = keyless(tables, places, key)
    by_key: dict[str, int] = {}
    origin: list[dict[str, str]] = []               # row -> column -> where its value came from
    seen: set[tuple] = set()
    for t, place in zip(tables, places):
        out.counts.append((t.name, len(t.rows), [c for c in cols if c not in place]))
        for n, cells in t.rows:
            row = {c: v for c, v in zip(place, cells) if v is not None}
            where = f"{t.name}: {n}"
            k = key_of(row.get(key)) if key else ""
            out.no_key += bool(key and not k)
            if k and k in by_key:
                _merge(out, origin, by_key[k], row, where, key, last_wins)
                continue
            if not k:
                mark = tuple(same(row.get(c)) for c in cols)
                if mark in seen:
                    out.twice += 1
                    if unique:
                        out.dropped += 1
                        continue
                seen.add(mark)
            else:
                by_key[k] = len(out.rows)
            out.rows.append(row)
            out.sources.append(where)
            origin.append(dict.fromkeys(row, where))
    return out


def keyless(tables: list[Table], places: list[list[str]], key: str) -> list[tuple[str, str]]:
    """Tables without the key, and which of their columns holds values that are keys elsewhere."""
    known = {key_of(r[p.index(key)]) for t, p in zip(tables, places) if key in p for _, r in t.rows}
    known = {k for k in known if len(k) >= 5}                   # short values are alike by chance
    out = []
    for t, place in zip(tables, places):
        if key not in place:
            hits = [len({key_of(r[i]) for _, r in t.rows} & known) for i in range(len(place))]
            out.append((t.name, t.headings[hits.index(max(hits))] if max(hits) else ""))
    return out


def _merge(out: Joined, origin: list[dict[str, str]], at: int, new: dict, where: str, key: str, last_wins: bool) -> None:
    row, source = out.rows[at], origin[at]
    out.merged += 1
    out.sources[at] += f"; {where}"
    for c, v in new.items():
        if c not in row:
            row[c], source[c] = v, where
        elif c != key and same(row[c]) != same(v):
            kept, lost = ((v, where), (row[c], source[c])) if last_wins else ((row[c], source[c]), (v, where))
            out.conflicts.append({label(key): row[key], "column": c, "kept": kept[0], "from": kept[1], "not kept": lost[0], "it was in": lost[1]})
            row[c], source[c] = kept


@dataclass
class Difference:
    changes: list[dict]
    new: int = 0
    gone: int = 0
    changed: int = 0
    notes: list[str] = field(default_factory=list)


def compare(old: Table, now: Table, key: str, same_as: list[str] | None = None) -> Difference:
    called = names(same_as or [])
    cols, places = columns([old, now], called)
    key = find(cols, key, called)
    sides: list[dict[str, dict]] = []
    out = Difference([])
    for t, place in zip((old, now), places):
        if key not in place:
            raise TableError(f"{t.name} has no column {key!r}")
        rows: dict[str, dict] = {}
        twice = empty = 0
        for _, cells in t.rows:
            row = {c: v for c, v in zip(place, cells) if v is not None}
            k = key_of(row.get(key))
            empty += not k
            twice += k in rows
            if k:
                rows.setdefault(k, row)
        if twice:
            out.notes.append(f"{t.name}: {twice} rows have a {key} that came before; the first one was compared")
        if empty:
            out.notes.append(f"{t.name}: {empty} rows without {key} were not compared")
        sides.append(rows)
    a, b = sides
    both = [c for c in cols if all(c in p for p in places)]
    for c in cols:
        if c not in both:
            out.notes.append(f"{c}: only in {old.name if c in places[0] else now.name}, not compared")
    for k, row in b.items():
        if k not in a:
            out.new += 1
            out.changes.append({"change": "new", label(key): row[key]} | {f"now: {c}": v for c, v in row.items() if c != key})
            continue
        diff = [c for c in both if c != key and same(a[k].get(c)) != same(row.get(c))]
        out.changed += bool(diff)
        out.changes += [{"change": "changed", label(key): row[key], "column": c, "before": a[k].get(c), "now": row.get(c)} for c in diff]
    for k, row in a.items():
        if k not in b:
            out.gone += 1
            out.changes.append({"change": "gone", label(key): row[key]})
    return out
