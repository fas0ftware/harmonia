# Harmonia

![Version](https://img.shields.io/badge/version-0.2.0-blue)
![Python](https://img.shields.io/badge/python-3.11%2B-blue)
![Dependencies](https://img.shields.io/badge/dependencies-none-brightgreen)
![License](https://img.shields.io/badge/license-MIT-green)

Puts many Excel and CSV files into one clean table: columns by their headings, rows by a key such as a phone number. What does not
agree is written down, not hidden. Named after the Greek goddess of concord.

![Three untidy lists become one](docs/join.svg)

*The people and the shop in the picture are made up (`demo`).*

## Start

```sh
git clone https://github.com/fas0ftware/harmonia && cd harmonia
python3 -m harmonia demo lists                         # three made-up, untidy lists
python3 -m harmonia look lists                         # what is in them
python3 -m harmonia join lists -o all.xlsx --key Phone --phones Phone --same "Phone=Tel"
```

`lists` can be a folder, or name the files one by one: `.xlsx`, `.csv`, `.tsv`, in any mix.

## Join

- **Headings:** `Müşteri Adı`, `MUSTERI_ADI` and `musteri adi` are one column. Different words are joined only when you say so, with
  `--same "Phone=Tel=GSM"`; Harmonia suggests pairs that look alike.
- **Key:** with `--key Phone` rows with the same phone become one row, and empty cells are filled from the others.
  `+90 555 000 11 01`, `0555-0001101` and `5550001101` (Excel ate the zero) are one Turkish mobile number.
- **Phones:** `--phones Phone` also writes them in one way, `+90 555 000 11 01`. Numbers from abroad stay as they are, and so does
  what is not surely a phone number; you are told how many. It knows only Turkish numbers. `compare` has the option too.
- **Conflicts:** when two files say different things, the earlier file is kept (`--last-wins`: the later one). The other value goes
  to the sheet *Conflicts*, with the file and row of both.
- **Source:** each row says which file and row it came from (`--no-source` leaves that out).
- Without a key every row is kept; `--unique` leaves out rows that are the same in every column.

## Compare

```sh
python3 -m harmonia compare stock-november.xlsx stock-december.xlsx --key Code -o changes.xlsx
```

It says which rows are new or gone, and which values changed.

## It does not guess in silence

- `1.299` can be 1299 or 1.299. The other rows of the column decide; when they cannot, the column stays text and you are asked for
  `--decimal`. The same goes for `03/04/2026` and `--dates`.
- Phone numbers, barcodes and codes such as `007` stay as they are.
- A last row that begins with Total or Toplam is left out, and it says so.
- A file that cannot be read, or one without the key column, is named.
- Your files are only read. The result is written completely or not at all.

Exit code `0`: all is well; `3`: written, but there are conflicts, unread files or files without the key; `1`: nothing written.

## Limits

- Formulas give the value that Excel saved. Colours, comments and merged cells do not come along.
- The first sheet of a file is read; `--all-sheets` takes them all. Old `.xls` files must be saved as `.xlsx` first.
- `Ada Örnek` and `A. Örnek` are two people. It does not match names that are only similar.

## How it was checked

400 random sets of lists are joined in every test run: each value of each file must be in the result, in its row or among its
conflicts. The Excel files were opened with LibreOffice, and files saved by LibreOffice were read back.

```sh
pip install -r requirements-dev.txt
python -m pytest -q
```

## License

MIT
