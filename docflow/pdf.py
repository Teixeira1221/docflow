"""Render a document to a clean A4 PDF."""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.enums import TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from .workbook import Document

LABELS = {
    "en": {"to": "Bill to", "date": "Date", "due": "Due date", "nif": "VAT no.", "desc": "Description", "qty": "Qty",
           "price": "Unit price", "vat": "VAT", "amount": "Amount", "subtotal": "Subtotal", "total": "Total",
           "pay": "Payment details", "notes": "Notes",
           "footer": "This document is not a tax invoice."},
    "pt": {"to": "Cliente", "date": "Data", "due": "Vencimento", "nif": "NIF", "desc": "Descrição", "qty": "Qtd.",
           "price": "Preço unit.", "vat": "IVA", "amount": "Valor", "subtotal": "Subtotal", "total": "Total",
           "pay": "Dados de pagamento", "notes": "Observações",
           "footer": "Este documento não serve de fatura."},
}

ACCENT = colors.HexColor("#111827")
MUTED = colors.HexColor("#6B7280")
LINE = colors.HexColor("#E5E7EB")


def eur(value: Decimal, lang: str = "en") -> str:
    text = f"{value:,.2f}"
    if lang == "pt":  # 1.234,56 €
        return text.replace(",", " ").replace(".", ",").replace(" ", ".") + " €"
    return "€" + text


def _num(value: Decimal) -> str:
    return f"{value.normalize():f}"


def render(doc: Document, company: dict[str, str], out: str | Path, lang: str = "en") -> Path:
    t = LABELS.get(lang, LABELS["en"])
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    styles = getSampleStyleSheet()
    small = ParagraphStyle("small", parent=styles["Normal"], fontSize=9, leading=12, textColor=MUTED)
    body = ParagraphStyle("body", parent=styles["Normal"], fontSize=10, leading=13)
    title = ParagraphStyle("title", parent=styles["Title"], fontSize=20, alignment=TA_RIGHT, textColor=ACCENT, spaceAfter=2)
    right = ParagraphStyle("right", parent=small, alignment=TA_RIGHT)

    def esc(s: str) -> str:
        return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br/>")

    seller = [f"<b>{esc(company.get('name', ''))}</b>"]
    seller += [esc(company[k]) for k in ("address", "email", "phone") if company.get(k)]
    if company.get("nif"):
        seller.append(f"{t['nif']}: {esc(company['nif'])}")
    meta = [f"<b>{esc(doc.number)}</b>", f"{t['date']}: {doc.date:%d/%m/%Y}"]
    if doc.due_date:
        meta.append(f"{t['due']}: {doc.due_date:%d/%m/%Y}")

    header = Table(
        [[Paragraph("<br/>".join(seller), body), [Paragraph(esc(doc.type), title), Paragraph("<br/>".join(meta), right)]]],
        colWidths=[95 * mm, 85 * mm],
    )
    header.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0)]))

    client = [f"<b>{esc(doc.client)}</b>"] + [esc(x) for x in (doc.client_address, doc.client_email) if x]
    if doc.client_nif:
        client.append(f"{t['nif']}: {esc(doc.client_nif)}")

    rows = [[t["desc"], t["qty"], t["price"], t["vat"], t["amount"]]]
    for ln in doc.lines:
        desc = esc(ln.description) + (f" <font color='#6B7280'>(-{_num(ln.discount)}%)</font>" if ln.discount else "")
        rows.append([Paragraph(desc, body), _num(ln.quantity), eur(ln.unit_price, lang), f"{_num(ln.vat_rate)}%",
                     eur(ln.net, lang)])
    lines = Table(rows, colWidths=[82 * mm, 18 * mm, 30 * mm, 16 * mm, 34 * mm], repeatRows=1)
    lines.setStyle(TableStyle([
        ("FONT", (0, 0), (-1, 0), "Helvetica-Bold", 9),
        ("FONT", (0, 1), (-1, -1), "Helvetica", 10),
        ("TEXTCOLOR", (0, 0), (-1, 0), MUTED),
        ("LINEBELOW", (0, 0), (-1, 0), 0.8, ACCENT),
        ("LINEBELOW", (0, 1), (-1, -1), 0.4, LINE),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))

    totals = [[t["subtotal"], eur(doc.subtotal, lang)]]
    totals += [[f"{t['vat']} {_num(rate)}%", eur(amount, lang)] for rate, amount in doc.vat_by_rate.items()]
    totals.append([t["total"], eur(doc.total, lang)])
    tot = Table(totals, colWidths=[40 * mm, 34 * mm], hAlign="RIGHT")
    tot.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "RIGHT"),
        ("FONT", (0, 0), (-1, -2), "Helvetica", 10),
        ("FONT", (0, -1), (-1, -1), "Helvetica-Bold", 12),
        ("LINEABOVE", (0, -1), (-1, -1), 0.8, ACCENT),
        ("TOPPADDING", (0, -1), (-1, -1), 8),
    ]))

    story = [header, Spacer(1, 12 * mm), Paragraph(t["to"].upper(), small), Paragraph("<br/>".join(client), body),
             Spacer(1, 8 * mm), lines, Spacer(1, 4 * mm), tot]
    if company.get("iban"):
        story += [Spacer(1, 10 * mm), Paragraph(t["pay"].upper(), small), Paragraph(f"IBAN: {esc(company['iban'])}", body)]
    if doc.notes:
        story += [Spacer(1, 6 * mm), Paragraph(t["notes"].upper(), small), Paragraph(esc(doc.notes), body)]

    def footer(canvas, _):
        canvas.saveState()
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(MUTED)
        canvas.drawString(15 * mm, 10 * mm, f"{company.get('name', '')} · {doc.number}")
        canvas.drawRightString(A4[0] - 15 * mm, 10 * mm, company.get("footer", t["footer"]))
        canvas.restoreState()

    pdf = SimpleDocTemplate(str(out), pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=15 * mm,
                            bottomMargin=18 * mm, title=f"{doc.type} {doc.number}", author=company.get("name", ""))
    pdf.build(story, onFirstPage=footer, onLaterPages=footer)
    return out
