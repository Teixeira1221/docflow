"""Excel summary: every document, plus totals per client and per month."""

from __future__ import annotations

from collections import defaultdict
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from .workbook import Document

EURO = '#,##0.00 "€"'


def _sheet(wb: Workbook, title: str, header: list[str], rows: list[list], money_cols: set[int]):
    ws = wb.create_sheet(title)
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="111827")
    for row in rows:
        ws.append([float(v) if isinstance(v, Decimal) else v for v in row])
    for col in money_cols:
        for (cell,) in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            cell.number_format = EURO
    for i, name in enumerate(header, start=1):
        width = max([len(str(name))] + [len(str(r[i - 1])) for r in rows]) + 2
        ws.column_dimensions[get_column_letter(i)].width = min(width, 45)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


def write_summary(docs: list[Document], out: str | Path) -> Path:
    wb = Workbook()
    wb.remove(wb.active)
    _sheet(wb, "Documents", ["Document", "Type", "Date", "Due date", "Client", "Email", "Subtotal", "VAT", "Total"],
           [[d.number, d.type, d.date, d.due_date, d.client, d.client_email, d.subtotal, d.vat, d.total] for d in docs],
           {7, 8, 9})

    per_client: dict[str, list[Decimal]] = defaultdict(lambda: [Decimal(0), Decimal(0), 0])
    per_month: dict[str, list[Decimal]] = defaultdict(lambda: [Decimal(0), Decimal(0), 0])
    for d in docs:
        for bucket in (per_client[d.client], per_month[f"{d.date:%Y-%m}"]):
            bucket[0] += d.subtotal
            bucket[1] += d.total
            bucket[2] += 1
    by_total = sorted(per_client.items(), key=lambda kv: -kv[1][1])
    _sheet(wb, "By client", ["Client", "Documents", "Subtotal", "Total"],
           [[c, n, s, t] for c, (s, t, n) in by_total], {3, 4})
    _sheet(wb, "By month", ["Month", "Documents", "Subtotal", "Total"],
           [[m, n, s, t] for m, (s, t, n) in sorted(per_month.items())], {3, 4})

    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out
