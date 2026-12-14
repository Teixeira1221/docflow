"""Read company details and document lines from an Excel workbook."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook

CENT = Decimal("0.01")
REQUIRED = ["document", "date", "client", "client_email", "description", "quantity", "unit_price", "vat_rate"]
OPTIONAL = ["type", "due_date", "client_nif", "client_address", "discount", "notes"]


class WorkbookError(ValueError):
    """A problem in the workbook, with the sheet and row so the user can fix it in Excel."""


def money(value: Decimal) -> Decimal:
    return value.quantize(CENT, rounding=ROUND_HALF_UP)


@dataclass
class Line:
    description: str
    quantity: Decimal
    unit_price: Decimal
    vat_rate: Decimal  # percent, e.g. 23
    discount: Decimal = Decimal(0)  # percent

    @property
    def net(self) -> Decimal:
        return money(self.quantity * self.unit_price * (1 - self.discount / 100))


@dataclass
class Document:
    number: str
    type: str
    date: date
    client: str
    client_email: str
    client_nif: str = ""
    client_address: str = ""
    due_date: date | None = None
    notes: str = ""
    lines: list[Line] = field(default_factory=list)

    @property
    def subtotal(self) -> Decimal:
        return sum((ln.net for ln in self.lines), Decimal(0))

    @property
    def vat_by_rate(self) -> dict[Decimal, Decimal]:
        """VAT grouped by rate, as Portuguese documents show it (6%, 13%, 23%)."""
        bases: dict[Decimal, Decimal] = {}
        for ln in self.lines:
            bases[ln.vat_rate] = bases.get(ln.vat_rate, Decimal(0)) + ln.net
        return {rate: money(base * rate / 100) for rate, base in sorted(bases.items())}

    @property
    def vat(self) -> Decimal:
        return sum(self.vat_by_rate.values(), Decimal(0))

    @property
    def total(self) -> Decimal:
        return self.subtotal + self.vat

    @property
    def filename(self) -> str:
        safe = "".join(c if c.isalnum() or c in "-_" else "-" for c in self.number)
        return f"{safe}.pdf"


def _decimal(value, where: str, name: str) -> Decimal:
    if value is None or value == "":
        return Decimal(0)
    try:
        # Excel gives floats; text may use a comma ("12,50") or a € sign
        text = str(value).replace("€", "").replace("%", "").replace(" ", "").strip()
        if "," in text:
            text = text.replace(".", "").replace(",", ".")
        return Decimal(text)
    except InvalidOperation:
        raise WorkbookError(f"{where}: '{name}' must be a number, got {value!r}") from None


def _date(value, where: str, name: str) -> date | None:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(str(value).strip(), fmt).date()
        except ValueError:
            pass
    raise WorkbookError(f"{where}: '{name}' must be a date like 2026-12-31 or 31/12/2026, got {value!r}")


def read_company(path: str | Path) -> dict[str, str]:
    wb = load_workbook(path, read_only=True, data_only=True)
    if "company" not in wb.sheetnames:
        raise WorkbookError("The workbook needs a 'company' sheet (column A: field, column B: value).")
    return {str(k).strip().lower(): str(v or "").strip() for k, v, *_ in wb["company"].iter_rows(values_only=True) if k}


def read_documents(path: str | Path) -> list[Document]:
    """One row per line; rows with the same 'document' number become one document."""
    wb = load_workbook(path, read_only=True, data_only=True)
    if "documents" not in wb.sheetnames:
        raise WorkbookError("The workbook needs a 'documents' sheet.")
    rows = wb["documents"].iter_rows(values_only=True)
    header = [str(h or "").strip().lower() for h in next(rows, [])]
    missing = [c for c in REQUIRED if c not in header]
    if missing:
        raise WorkbookError(f"'documents' sheet is missing columns: {', '.join(missing)}")

    docs: dict[str, Document] = {}
    for n, row in enumerate(rows, start=2):
        rec = {h: v for h, v in zip(header, row, strict=False) if h}  # rows can be shorter than the header
        if not any(v not in (None, "") for v in rec.values()):
            continue  # blank row
        where = f"documents row {n}"
        number = str(rec.get("document") or "").strip()
        if not number:
            raise WorkbookError(f"{where}: 'document' is empty")
        if number not in docs:
            email = str(rec.get("client_email") or "").strip()
            if "@" not in email:
                raise WorkbookError(f"{where}: 'client_email' is not a valid email ({email!r})")
            docs[number] = Document(
                number=number,
                type=str(rec.get("type") or "Pro-forma invoice").strip(),
                date=_date(rec.get("date"), where, "date") or date.today(),
                due_date=_date(rec.get("due_date"), where, "due_date"),
                client=str(rec.get("client") or "").strip(),
                client_email=email,
                client_nif=str(rec.get("client_nif") or "").strip(),
                client_address=str(rec.get("client_address") or "").strip(),
                notes=str(rec.get("notes") or "").strip(),
            )
        quantity = _decimal(rec.get("quantity"), where, "quantity")
        if quantity <= 0:
            raise WorkbookError(f"{where}: 'quantity' must be greater than 0")
        docs[number].lines.append(
            Line(
                description=str(rec.get("description") or "").strip(),
                quantity=quantity,
                unit_price=_decimal(rec.get("unit_price"), where, "unit_price"),
                vat_rate=_decimal(rec.get("vat_rate"), where, "vat_rate"),
                discount=_decimal(rec.get("discount"), where, "discount"),
            )
        )
    return list(docs.values())
