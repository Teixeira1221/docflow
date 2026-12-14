from decimal import Decimal

import pytest
from openpyxl import Workbook, load_workbook

from docflow import mailer
from docflow.cli import main
from docflow.example import write_example
from docflow.pdf import eur
from docflow.workbook import WorkbookError, read_company, read_documents


@pytest.fixture
def book(tmp_path):
    return write_example(tmp_path / "book.xlsx")


def test_reads_and_groups_documents(book):
    docs = read_documents(book)
    assert [d.number for d in docs] == ["ORC-2026-014", "PF-2026-031", "PF-2026-032"]
    quote = docs[0]
    assert len(quote.lines) == 2
    # 650 + 12 × 15 × 0.9 = 812; VAT 23% = 186.76
    assert quote.subtotal == Decimal("812.00")
    assert quote.vat == Decimal("186.76")
    assert quote.total == Decimal("998.76")
    assert read_company(book)["name"] == "Algarve Web Studio"


def test_vat_grouped_by_rate(tmp_path):
    path = tmp_path / "b.xlsx"
    wb = Workbook()
    wb.active.title = "company"
    ws = wb.create_sheet("documents")
    ws.append(["document", "date", "client", "client_email", "description", "quantity", "unit_price", "vat_rate"])
    ws.append(["A1", "31/12/2026", "Hotel", "h@x.pt", "Room", 2, "50,00", "6"])
    ws.append(["A1", "", "", "", "Dinner", 1, "40", "13%"])
    ws.append([None] * 8)  # blank rows are ignored
    wb.save(path)
    (doc,) = read_documents(path)
    assert doc.vat_by_rate == {Decimal(6): Decimal("6.00"), Decimal(13): Decimal("5.20")}
    assert doc.total == Decimal("151.20")
    assert doc.date.isoformat() == "2026-12-31"


@pytest.mark.parametrize(
    "row, message",
    [
        (["A1", "2026-12-01", "C", "c@x.pt", "Item", "two", 10, 23], "'quantity' must be a number"),
        (["A1", "2026-12-01", "C", "not-an-email", "Item", 1, 10, 23], "client_email"),
        (["A1", "someday", "C", "c@x.pt", "Item", 1, 10, 23], "'date' must be a date"),
        (["A1", "2026-12-01", "C", "c@x.pt", "Item", 0, 10, 23], "greater than 0"),
    ],
)
def test_errors_point_to_the_row(tmp_path, row, message):
    path = tmp_path / "bad.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "documents"
    ws.append(["document", "date", "client", "client_email", "description", "quantity", "unit_price", "vat_rate"])
    ws.append(row)
    wb.save(path)
    with pytest.raises(WorkbookError, match="row 2") as err:
        read_documents(path)
    assert message in str(err.value)


def test_missing_columns(tmp_path):
    path = tmp_path / "bad.xlsx"
    wb = Workbook()
    wb.active.title = "documents"
    wb.active.append(["document", "client"])
    wb.save(path)
    with pytest.raises(WorkbookError, match="missing columns"):
        read_documents(path)


def test_euro_formats():
    assert eur(Decimal("1234.5"), "pt") == "1.234,50 €"
    assert eur(Decimal("1234.5"), "en") == "€1,234.50"


def test_build_and_report_cli(book, tmp_path, capsys):
    out = tmp_path / "pdfs"
    assert main(["build", str(book), "-o", str(out), "--lang", "pt"]) == 0
    pdf = (out / "ORC-2026-014.pdf").read_bytes()
    assert pdf.startswith(b"%PDF") and len(pdf) > 1500
    assert main(["report", str(book), str(tmp_path / "s.xlsx")]) == 0
    summary = load_workbook(tmp_path / "s.xlsx")
    assert summary.sheetnames == ["Documents", "By client", "By month"]
    assert summary["By client"]["A2"].value == "Casa Azul Guesthouse"  # biggest client first


def test_unknown_document_is_an_error(book, tmp_path, capsys):
    assert main(["build", str(book), "-o", str(tmp_path), "--only", "NOPE"]) == 2
    assert "Unknown document" in capsys.readouterr().err


class FakeSMTP:
    def __init__(self, fail_for=()):
        self.sent, self.fail_for = [], fail_for

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False

    def send_message(self, msg):
        if msg["To"] in self.fail_for:
            raise OSError("mailbox unavailable")
        self.sent.append(msg)


def test_send_once_and_keep_going_after_a_failure(book, tmp_path, monkeypatch):
    smtp = FakeSMTP(fail_for={"geral@marinadive.example"})
    monkeypatch.setattr(mailer, "smtp_from_env", lambda: smtp)
    monkeypatch.setenv("MAIL_FROM", "billing@studio.pt")
    log = tmp_path / "sent.csv"
    args = ["send", str(book), "-o", str(tmp_path / "out"), "--log", str(log), "--lang", "pt", "--bcc", "copy@studio.pt"]

    assert main(args) == 1  # one failed
    assert [m["To"] for m in smtp.sent] == ["reservas@casaazul.example", "cafe.central@example.pt"]
    first = smtp.sent[0]
    assert first["Bcc"] == "copy@studio.pt" and first["Reply-To"] == "hello@algarvewebstudio.pt"
    assert "998,76 €" in first.get_body().get_content()
    assert [p.get_filename() for p in first.iter_attachments()] == ["ORC-2026-014.pdf"]

    # rerun: only the failed one is retried
    smtp.sent, smtp.fail_for = [], set()
    assert main(args) == 0
    assert [m["To"] for m in smtp.sent] == ["geral@marinadive.example"]


def test_dry_run_sends_nothing(book, tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(mailer, "smtp_from_env", lambda: pytest.fail("must not connect"))
    assert main(["send", str(book), "-o", str(tmp_path), "--dry-run", "--log", str(tmp_path / "l.csv")]) == 0
    assert capsys.readouterr().out.count("would send") == 3
