import csv
import io
import json
import random
import zipfile
from datetime import date, datetime
from xml.etree import ElementTree

import pytest

from harmonia import __main__ as cli
from harmonia import demo, join, out, table, xlsx
from harmonia.table import Table, TableError, dates, fold, key_of, make, numbers, phone, same


def of(name, headings, *rows):
    return Table(name, headings, [(i, list(r)) for i, r in enumerate(rows, 2)])


def book(*sheets):
    return out.to_xlsx([(n, cols, [dict(zip(cols, r)) for r in rows]) for n, cols, rows in sheets])


# ---------- headings and values ----------
@pytest.mark.parametrize("a,b", [("Müşteri Adı", "MUSTERI_ADI"), ("İL", "il"), ("ILÇE", "ilçe"), ("e-mail", "E Mail"), ("Straße", "STRASSE"), ("名前", "名前")])
def test_headings_that_are_one(a, b):
    assert fold(a) == fold(b)


def test_headings_that_are_not_one():
    assert len({fold(x) for x in ("%", "#", "Tel", "Tel 2", "名前")}) == 5


@pytest.mark.parametrize("a,b", [("+90 555 000 11 22", 5550001122), ("0555-0001122", "(0555) 000 11 22"), ("0090 555 000 11 22", "5550001122"), ("A-1", "a-1"), (5, "5"), (5.0, 5),
                                 ("ali  VELİ", "Ali Veli"), ("IŞIK", "ışık"), (1299.5, "1299.5")])
def test_keys_that_are_one(a, b):
    assert key_of(a) == key_of(b)


@pytest.mark.parametrize("a,b", [("12.5", "125"), ("1-2", "12"), ("2026-01-02", "20260102"), ("+90 212 000 11 22", "2120001122"), (None, "0"), ("a b", "ab")])
def test_keys_that_are_not_one(a, b):
    assert key_of(a) != key_of(b)


@pytest.mark.parametrize("texts,want", [
    (["1.299,50", "75"], [1299.5, 75]), (["1,299.50", "0.5"], [1299.5, 0.5]), (["1.299", "7,5"], [1299, 7.5]), (["1.234.567"], [1234567]), (["-3", "+4"], [-3, 4]),
    (["007", "5"], []), (["5551234567"], []), (["1.5", "1,5"], []), (["12 TL"], []), (["1.2.3"], []), (["12", "x"], []), (["9" * 9 + ",5"], [999999999.5])])
def test_numbers(texts, want):
    assert numbers(texts) == (want, "")


def test_what_can_be_read_in_two_ways_stays_and_is_told():
    t = make("a", [(1, ["P", "D"]), (2, ["1.299", "03/04/2026"])])
    assert t.rows == [(2, ["1.299", "03/04/2026"])] and len(t.notes) == 2 and "--decimal" in t.notes[0] and "--dates" in t.notes[1]
    assert make("a", [(1, ["P", "D"]), (2, ["1.299", "03/04/2026"])], ",", False).rows == [(2, [1299, date(2026, 4, 3)])]
    assert make("a", [(1, ["P", "D"]), (2, ["1.299", "03/04/2026"])], ".", True).rows == [(2, [1.299, date(2026, 3, 4)])]


@pytest.mark.parametrize("texts,want", [
    (["31.12.2026", "1.2.26"], [date(2026, 12, 31), date(2026, 2, 1)]), (["2026-12-31"], [date(2026, 12, 31)]), (["12/31/2026"], [date(2026, 12, 31)]), (["31.02.2026"], []),
    (["1-2-3"], []), (["1.2.2026", "x"], []), (["123.4.2026"], [])])
def test_dates(texts, want):
    assert dates(texts) == (want, "")


# ---------- reading ----------
def test_a_real_looking_export():
    rows = [(1, ["Shop report"]), (3, ["Name", "Amount", "", "name"]), (4, ["Ada", "5", "x", "b"]), (5, ["Name", "Amount", "", "name"]), (6, ["-", "7,5"]), (7, ["Genel Toplam", "12,5"])]
    t = make("a", xlsx.trim(rows))
    assert t.headings == ["Name", "Amount", "column 3", "name (2)"] and [n for n, _ in t.rows] == [4, 6] and t.rows[1][1] == ["-", 7.5, None, None]
    assert any("row 7 is a total" in n for n in t.notes) and any("repeated" in n for n in t.notes)
    assert make("a", xlsx.trim(rows), totals=True).rows[-1][0] == 7


def test_long_rows_lose_nothing():
    assert make("a", [(1, ["A"]), (2, ["1", "extra"])]).rows == [(2, [1, "extra"])]


def test_csv_rows_know_their_line():
    assert table.csv_rows(b'a;b\n\n"x\ny";2\n3;4\n') == [(1, ["a", "b"]), (3, ["x\ny", "2"]), (5, ["3", "4"])]
    assert table.csv_rows("Ad;Şehir\nİ;ğ".encode("cp1254"))[1] == (2, ["İ", "ğ"]) and table.csv_rows("a\tb\n1\t2".encode("utf-16"))[1] == (2, ["1", "2"])


def test_excel_there_and_back(tmp_path):
    day, moment = date(2026, 2, 28), datetime(2026, 2, 28, 13, 45)
    values = [["007", 5, 1.25, day], ["=1+1", -3, 1e-7, moment], ["ş<&>\n", 10 ** 14, 0.1, None], [None, 5550001122, 2.5, date(1950, 5, 6)]]
    f = tmp_path / "a.xlsx"
    f.write_bytes(book(("One", ["a", "b", "c", "d"], values), ("Two", ["a"], [["z"]])))
    t = table.load(f)[0]
    assert [r for _, r in t.rows] == [["007", 5, 1.25, day], ["=1+1", -3, 1e-7, moment], ["ş<&>", 10 ** 14, 0.1, None], [None, 5550001122, 2.5, date(1950, 5, 6)]]
    assert "only the sheet 'One'" in t.notes[0] and [t.name for t in table.load(f, True)] == ["a.xlsx / One", "a.xlsx / Two"]


@pytest.mark.parametrize("raw", [b"", b"a", b"a\0b\n1", b"PK\x03\x04junk", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1", b"a,b\n", b"a\nTotal\n"])
def test_bad_files_are_explained(tmp_path, raw):
    (tmp_path / "x.csv").write_bytes(raw)
    with pytest.raises(TableError):
        table.load(tmp_path / "x.csv")


def test_damaged_excel_files():
    good, r = book(("One", ["a", "b"], [["x", 5], [date(2026, 1, 1), 1.5]])), random.Random(1)
    for _ in range(400):
        b = bytearray(good)
        for _ in range(r.randint(1, 8)):
            b[r.randrange(len(b))] = r.randrange(256)
        try:
            xlsx.read(bytes(b))
        except xlsx.XlsxError:
            pass


# ---------- joining ----------
A = of("a", ["Name", "Phone", "City"], ["Ada", "0555 000 11 01", None], ["Cem", None, "x"])
B = of("b", ["TEL", "name", "city"], ["+905550001101", "ADA", "İzmir"], ["5550001109", "Ece", None], ["0555 000 11 01", "Ada B.", "izmir"])


def test_join_by_key():
    j = join.join([A, B], "phone", ["Phone=Tel"])
    assert j.columns == ["Name", "Phone", "City"] and len(j.rows) == 3 and j.merged == 2 and j.no_key == 1
    assert j.rows[0] == {"Name": "Ada", "Phone": "0555 000 11 01", "City": "İzmir"} and j.sources[0] == "a: 2; b: 2; b: 4"
    assert j.conflicts == [{"Phone": "0555 000 11 01", "column": "Name", "kept": "Ada", "from": "a: 2", "not kept": "Ada B.", "it was in": "b: 4"}]
    j = join.join([A, B], "phone", ["Phone=Tel"], last_wins=True)
    assert j.rows[0]["Name"] == "Ada B." and j.conflicts[0]["kept"] == "Ada B." and j.conflicts[0]["not kept"] == "Ada"


def test_a_table_without_the_key_is_told():
    assert join.join([A, B], "phone").keyless == [("b", "TEL")]
    assert join.join([A, of("c", ["x"], ["y"])], "phone").keyless == [("c", "")]


def test_twice():
    t = of("a", ["x", "y"], ["Ada", 1], ["ADA ", 1], ["Ada", 2])
    assert (len(join.join([t]).rows), join.join([t]).twice) == (3, 1) and len(join.join([t], unique=True).rows) == 2


def test_hints_and_mistakes():
    a, b = of("a", ["Telefon", "x"], [1, 2]), of("b", ["Tel", "E-posta"], [1, 2])
    assert join.join([a, b]).hints == [("Telefon", "Tel")]
    for bad in (["a"], ["a="], ["a=b", "c=b"]):
        with pytest.raises(TableError):
            join.join([a, b], same_as=bad)
    with pytest.raises(TableError, match="two of its columns"):
        join.join([b], same_as=["Tel=E-posta"])
    with pytest.raises(TableError, match="there are: Telefon"):
        join.join([a], "phone")


def test_random_lists_lose_nothing():
    """Every value of every file is in the result: in its row, or among the conflicts of its row."""
    r = random.Random(7)
    for _ in range(400):
        tables = []
        for n in range(r.randint(1, 4)):
            heads = r.sample(["Key", "A", "B", "C", "from"], r.randint(1, 5))
            tables.append(of(f"t{n}", [r.choice([h, h.upper(), h.lower()]) for h in heads], *[[r.choice([None, 1, 2, "x", "X", "y", 1.5]) for _ in heads] for _ in range(r.randint(1, 6))]))
        cols = {fold(h) for t in tables for h in t.headings}
        key = r.choice(["", *(["key"] if "key" in cols else []), *(["from"] if "from" in cols else [])])
        j = join.join(tables, key, last_wins=r.random() < .5)
        at = {s: i for i, x in enumerate(j.sources) for s in x.split("; ")}
        assert len(at) == sum(len(t.rows) for t in tables) == len(j.rows) + j.merged
        for t in tables:
            for n, cells in t.rows:
                row = {fold(k): v for k, v in j.rows[at[f"{t.name}: {n}"]].items()}
                for h, v in zip(t.headings, cells):
                    if v is None or same(row[fold(h)]) == same(v):
                        continue
                    who = join.label(join.find(j.columns, key, {}))
                    assert any(same(c[who]) == same(row[key]) and fold(c["column"]) == fold(h) and same(v) in (same(c["kept"]), same(c["not kept"])) for c in j.conflicts)


# ---------- comparing ----------
def test_compare():
    old = of("old", ["Code", "Price", "Old"], ["a", 1, 1], ["b", 2, 1], ["B", 9, 1], [None, 1, 1])
    d = join.compare(old, of("new", ["price", "CODE", "Add"], [1.0, "A", 5], [3, "c", 5]), "code")
    assert (d.new, d.gone, d.changed) == (1, 1, 0) and d.changes == [{"change": "new", "Code": "c", "now: Price": 3, "now: Add": 5}, {"change": "gone", "Code": "b"}]
    assert len(d.notes) == 4
    d = join.compare(old, of("new", ["Code", "Price"], ["a", None], ["b", 2]), "Code")
    assert d.changes == [{"change": "changed", "Code": "a", "column": "Price", "before": 1, "now": None}]


# ---------- the whole program ----------
def rows_of(path, sheet):
    return [r for _, r in xlsx.read(path.read_bytes(), sheet)[0]]


def test_demo(tmp_path, capsys):
    d, o = tmp_path / "d", tmp_path / "d" / "all.xlsx"
    assert cli.main(["demo", str(d)]) == 0 and cli.main(["demo", str(d)]) == 1
    run = ["join", str(d), "-o", str(o), "--key", "Phone"]
    assert cli.main(run) == 3 and '--same "Phone=Tel"?' in capsys.readouterr().out
    for _ in range(2):                              # the second time all.xlsx is there, and must not be read
        assert cli.main([*run, "--same", "Phone=Tel"]) == 3
        assert "3 tables, 8 rows -> 5 rows, 6 columns" in capsys.readouterr().out
    assert rows_of(o, "Conflicts")[1] == [5550001103, "Spent", 88.25, "1-shop.xlsx: 4", 93.25, "2-web.csv: 4"]
    assert rows_of(o, "Rows")[1][:4] == ["Ada Örnek", 5550001101, 1299.5, date(2026, 11, 3)] and len(rows_of(o, "Files")) == 4
    assert cli.main(["compare", str(d / "1-shop.xlsx"), str(d / "2-web.csv"), "--key", "Phone", "--same", "Phone=Tel", "-o", str(tmp_path / "c.xlsx")]) == 0
    assert "1 new, 1 gone, 1 changed" in capsys.readouterr().out
    assert cli.main(["look", str(d)]) == 0 and "E-mail: 3 filled" in capsys.readouterr().out


def test_a_file_that_cannot_be_read_is_not_hidden(tmp_path, capsys):
    (tmp_path / "a.csv").write_text("x,y\n1,2\n")
    (tmp_path / "b.csv").write_text("")
    o = tmp_path / "o.xlsx"
    assert cli.main(["join", str(tmp_path), "-o", str(o)]) == 3 and "NOT READ: b.csv" in capsys.readouterr().out
    assert "NOT READ" in str(rows_of(o, "Files"))
    before = o.read_bytes()
    assert cli.main(["join", str(tmp_path / "b.csv"), "-o", str(o)]) == 1 and o.read_bytes() == before
    assert cli.main(["join", str(tmp_path / "a.csv"), "-o", str(tmp_path / "a.csv")]) == 1 and (tmp_path / "a.csv").read_text() == "x,y\n1,2\n"
    with pytest.raises(SystemExit):
        cli.main(["join", str(tmp_path), "-o", "x.pdf"])


def test_files_by_name_and_two_with_one_name(tmp_path, capsys):
    for n in ("10.csv", "2.csv", "s/2.csv", ".hidden.csv", "~$2.xlsx"):
        (tmp_path / n).parent.mkdir(exist_ok=True)
        (tmp_path / n).write_text(f"x,y\n{n},1\n")
    o = tmp_path / "o" / "r.csv"
    o.parent.mkdir()
    assert cli.main(["join", str(tmp_path), str(tmp_path / "s"), str(tmp_path / "2.csv"), "-o", str(o)]) == 0
    got = list(csv.DictReader(io.StringIO(o.read_text("utf-8-sig"))))
    assert [(r["x"], r["Source"]) for r in got] == [("2.csv", "2.csv (1): 2"), ("10.csv", "10.csv: 2"), ("s/2.csv", "2.csv (2): 2")]


def test_result_is_safe():
    raw = out.to_csv(["a"], [{"a": "=1+1"}, {"a": "+90 555"}, {"a": "-"}, {"a": "@x"}, {"a": -5}])
    assert raw.decode("utf-8-sig").split() == ["a", "'=1+1", "+90", "555", "-", "'@x", "-5"]
    with zipfile.ZipFile(io.BytesIO(book(("a", ["=1"], [["=2"]])))) as z:
        for n in z.namelist():
            assert "<f" + ">" not in ElementTree.tostring(ElementTree.fromstring(z.read(n)), "unicode")
    assert "\x1b" not in cli.clean("\x1b[2J")


def test_demo_lists_are_made_up(tmp_path):
    demo.make(tmp_path / "d")
    assert json.dumps(sorted(p.name for p in (tmp_path / "d").iterdir())) == '["1-shop.xlsx", "2-web.csv", "3-newsletter.csv"]'


# ---------- phones ----------
@pytest.mark.parametrize("v,want", [
    (5550001101, "+90 555 000 11 01"), ("0555-0001101", "+90 555 000 11 01"), ("(0212) 000 11 22", "+90 212 000 11 22"), ("0090 555 000 1101", "+90 555 000 11 01"),
    ("+90 555 000 11 01", "+90 555 000 11 01"), ("+49 30 000000", "+49 30 000000"), ("0555.000.11.01", "+90 555 000 11 01"),
    ("2120001122", None), ("555 000 11", None), ("ask Ada", None), ("03.04.2026", None), (12.5, None), (None, None), ("0555 000 11 01 / 02", None), ("+90 1", None)])
def test_phone(v, want):
    assert phone(v) == want
    if want:
        assert phone(want) == want


def test_phones_in_one_way():
    a = of("a.csv", ["Name", "Phone"], ["Ada", 5550001101], ["Cem", "ask"], ["Ece", None])
    b = of("b.csv", ["Tel", "City"], ["0212 000 11 22", "X"], ["+90 555 000 11 01", "Y"])
    c = of("c.csv", ["Name"], ["Deniz"])
    assert join.phones([a, b, c], ["tel"], ["Phone=Tel"]) == [("a.csv: Phone", 1, "ask")]
    j = join.join([a, b, c], "Phone", ["Phone=Tel"])
    assert [r.get("Phone") for r in j.rows] == ["+90 555 000 11 01", "ask", None, "+90 212 000 11 22", None]
    with pytest.raises(TableError):
        join.phones([a], ["Fax"])


def test_phones_from_the_command_line(tmp_path, capsys):
    (tmp_path / "old.csv").write_text("Id,Phone\n1,5550001101\n2,x\n")
    (tmp_path / "new.csv").write_text("Id,Phone\n1,0555 000 11 01\n2,x\n")
    args = ["compare", str(tmp_path / "old.csv"), str(tmp_path / "new.csv"), "--key", "Id"]
    assert cli.main(args) == 0 and "1 changed" in capsys.readouterr().out
    assert cli.main([*args, "--phones", "Phone"]) == 0
    said = capsys.readouterr().out
    assert "0 changed" in said and "1 value kept as typed" in said
