"""Write an example workbook with the exact sheets and columns docflow expects."""

from __future__ import annotations

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

COMPANY = [
    ("name", "Algarve Web Studio"),
    ("address", "Rua do Comércio 10, 8500-000 Portimão"),
    ("email", "hello@algarvewebstudio.pt"),
    ("phone", "+351 282 000 000"),
    ("nif", "PT 500 000 000"),
    ("iban", "PT50 0000 0000 0000 0000 0000 0"),
]

HEADER = ["document", "type", "date", "due_date", "client", "client_nif", "client_email", "client_address",
          "description", "quantity", "unit_price", "vat_rate", "discount", "notes"]

ROWS = [
    ["ORC-2026-014", "Quote", date(2026, 12, 1), date(2026, 12, 31), "Casa Azul Guesthouse", "PT 123 456 789",
     "reservas@casaazul.example", "Portimão", "Website with booking form (PT/EN)", 1, 650, 23, 0,
     "Valid for 30 days. 50% on approval, 50% on delivery."],
    ["ORC-2026-014", "", "", "", "", "", "", "", "Hosting and maintenance (12 months)", 12, 15, 23, 10, ""],
    ["PF-2026-031", "Pro-forma invoice", date(2026, 12, 5), date(2026, 12, 20), "Marina Dive Center", "PT 987 654 321",
     "geral@marinadive.example", "Marina de Portimão", "Lead capture automation setup", 1, 380, 23, 0, ""],
    ["PF-2026-031", "", "", "", "", "", "", "", "Staff training (hours)", 2, 35, 23, 0, ""],
    ["PF-2026-032", "Pro-forma invoice", date(2026, 12, 10), date(2026, 12, 25), "Café Central", "",
     "cafe.central@example.pt", "Lagos", "Monthly sales report automation", 1, 120, 23, 0, ""],
]


def write_example(path: str | Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "company"
    for row in COMPANY:
        ws.append(row)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 12, 42

    docs = wb.create_sheet("documents")
    docs.append(HEADER)
    for cell in docs[1]:
        cell.font = Font(bold=True)
    for row in ROWS:
        docs.append(row)
    for col in "CD":
        for (cell,) in docs.iter_rows(min_row=2, min_col=ord(col) - 64, max_col=ord(col) - 64):
            cell.number_format = "DD/MM/YYYY"
    path = Path(path)
    wb.save(path)
    return path
