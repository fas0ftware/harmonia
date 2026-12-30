"""Made-up customer lists of a made-up shop, as untidy as real ones."""

from __future__ import annotations

from datetime import date
from pathlib import Path

from . import out
from .table import TableError


def make(folder: Path) -> None:
    if folder.exists() and any(folder.iterdir()):
        raise TableError(f"{folder} is not empty")
    folder.mkdir(parents=True, exist_ok=True)
    shop = [{"Name": "Ada Örnek", "Phone": 5550001101, "Spent": 1299.5, "Last visit": date(2026, 11, 3)},
            {"Name": "Baran Deneme", "Phone": 5550001102, "Spent": 240, "Last visit": date(2026, 10, 21)},
            {"Name": "Cem Sample", "Phone": 5550001103, "Spent": 88.25, "Last visit": date(2026, 12, 1)},
            {"Name": "Total", "Spent": 1627.75}]
    (folder / "1-shop.xlsx").write_bytes(out.to_xlsx([("Customers", ["Name", "Phone", "Spent", "Last visit"], shop)]))
    (folder / "2-web.csv").write_bytes("NAME;Tel;E-mail;spent\nada örnek;+90 555 000 11 01;ada@shop.example;1.299,50\nDeniz Muster;0555 000 11 04;deniz@shop.example;75,00\n"
                                       "Cem Sample;0555 000 11 03;cem@shop.example;93,25\n".encode("cp1254"))
    (folder / "3-newsletter.csv").write_text("E-Mail,Name,phone,City\nece@shop.example,Ece Placeholder,,İzmir\nbaran@shop.example,Baran Deneme,0555-0001102,Ankara\n", encoding="utf-8")
