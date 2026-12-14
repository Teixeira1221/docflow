"""Email each PDF to its client, once. A send log stops the same document going out twice."""

from __future__ import annotations

import csv
import os
import smtplib
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

from .pdf import eur
from .workbook import Document

TEMPLATES = {
    "en": ("{type} {number} – {company}",
           "Hello {client},\n\nPlease find attached {type_lower} {number}, total {total}.{due}\n\n"
           "If you have any questions, just reply to this email.\n\nBest regards,\n{company}"),
    "pt": ("{type} {number} – {company}",
           "Olá {client},\n\nSegue em anexo o documento {number} ({type_lower}), no valor total de {total}.{due}\n\n"
           "Para qualquer questão, basta responder a este email.\n\nCom os melhores cumprimentos,\n{company}"),
}
DUE = {"en": " Payment is due by {date}.", "pt": " Data de vencimento: {date}."}


def compose(doc: Document, company: dict[str, str], lang: str = "en") -> tuple[str, str]:
    subject, body = TEMPLATES.get(lang, TEMPLATES["en"])
    due = DUE.get(lang, DUE["en"]).format(date=f"{doc.due_date:%d/%m/%Y}") if doc.due_date else ""
    values = {"type": doc.type, "type_lower": doc.type.lower(), "number": doc.number, "client": doc.client,
              "total": eur(doc.total, lang), "due": due, "company": company.get("name", "")}
    return subject.format(**values), body.format(**values)


class SendLog:
    """CSV of documents already emailed. Safe to rerun the send command after a failure."""

    FIELDS = ["sent_at", "document", "email", "total"]

    def __init__(self, path: str | Path):
        self.path = Path(path)
        self.sent: set[str] = set()
        if self.path.exists():
            with open(self.path, newline="", encoding="utf-8") as f:
                self.sent = {row["document"] for row in csv.DictReader(f)}

    def add(self, doc: Document) -> None:
        new = not self.path.exists()
        with open(self.path, "a", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            if new:
                writer.writerow(self.FIELDS)
            writer.writerow([datetime.now().isoformat(timespec="seconds"), doc.number, doc.client_email, f"{doc.total:.2f}"])
        self.sent.add(doc.number)


def smtp_from_env() -> smtplib.SMTP:
    host = os.getenv("SMTP_HOST")
    if not host:
        raise RuntimeError("Set SMTP_HOST, SMTP_PORT, SMTP_USER and SMTP_PASSWORD to send emails (or use --dry-run).")
    smtp = smtplib.SMTP(host, int(os.getenv("SMTP_PORT", "587")), timeout=30)
    smtp.starttls()
    if os.getenv("SMTP_USER"):
        smtp.login(os.environ["SMTP_USER"], os.getenv("SMTP_PASSWORD", ""))
    return smtp


def build_message(doc: Document, pdf: Path, company: dict[str, str], sender: str, lang: str, bcc: str = "") -> EmailMessage:
    subject, body = compose(doc, company, lang)
    msg = EmailMessage()
    msg["From"], msg["To"], msg["Subject"] = sender, doc.client_email, subject
    if company.get("email"):
        msg["Reply-To"] = company["email"]
    if bcc:
        msg["Bcc"] = bcc  # keeps a copy in the company's inbox
    msg.set_content(body)
    msg.add_attachment(pdf.read_bytes(), maintype="application", subtype="pdf", filename=pdf.name)
    return msg
