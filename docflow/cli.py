"""Command line: example, build, send, report."""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

from . import mailer
from .example import write_example
from .pdf import eur, render
from .report import write_summary
from .workbook import WorkbookError, read_company, read_documents


def _select(docs, only: list[str] | None):
    if not only:
        return docs
    chosen = [d for d in docs if d.number in only]
    unknown = set(only) - {d.number for d in chosen}
    if unknown:
        raise WorkbookError(f"Unknown document(s): {', '.join(sorted(unknown))}")
    return chosen


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="docflow", description="Excel → branded PDF quotes and pro-forma invoices → email.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    ex = sub.add_parser("example", help="create an example workbook to start from")
    ex.add_argument("path", nargs="?", default="documents.xlsx")

    for name, help_ in (("build", "create one PDF per document"), ("send", "create the PDFs and email them to each client")):
        p = sub.add_parser(name, help=help_)
        p.add_argument("workbook")
        p.add_argument("-o", "--out", default="out", help="folder for the PDFs (default: out)")
        p.add_argument("--lang", choices=["en", "pt"], default="en")
        p.add_argument("--only", nargs="+", metavar="NUMBER", help="only these document numbers")
        if name == "send":
            p.add_argument("--dry-run", action="store_true", help="show what would be sent, send nothing")
            p.add_argument("--bcc", default=os.getenv("DOCFLOW_BCC", ""), help="copy every email to this address")
            p.add_argument("--log", default="sent.csv", help="send log (default: sent.csv)")

    rp = sub.add_parser("report", help="Excel summary by document, client and month")
    rp.add_argument("workbook")
    rp.add_argument("out", nargs="?", default="summary.xlsx")

    args = parser.parse_args(argv)
    try:
        return _run(args)
    except WorkbookError as exc:
        print(f"✗ {exc}", file=sys.stderr)
        return 2


def _run(args) -> int:
    if args.cmd == "example":
        print(f"Example workbook written to {write_example(args.path)}")
        return 0

    docs = read_documents(args.workbook)
    if args.cmd == "report":
        print(f"Summary of {len(docs)} documents written to {write_summary(docs, args.out)}")
        return 0

    company = read_company(args.workbook)
    docs = _select(docs, args.only)
    out = Path(args.out)
    pdfs = {d.number: render(d, company, out / d.filename, args.lang) for d in docs}
    if args.cmd == "build":
        for d in docs:
            print(f"✓ {pdfs[d.number]}  {d.client:<28} {eur(d.total, args.lang):>14}")
        return 0

    log = mailer.SendLog(args.log)
    pending = [d for d in docs if d.number not in log.sent]
    for d in docs:
        if d.number in log.sent:
            print(f"· {d.number} already sent, skipped")
    if args.dry_run:
        for d in pending:
            subject, _ = mailer.compose(d, company, args.lang)
            print(f"→ would send {d.filename} to {d.client_email}  ({subject})")
        return 0
    if not pending:
        print("Nothing to send.")
        return 0

    sender = os.getenv("MAIL_FROM") or os.getenv("SMTP_USER") or company.get("email", "")
    failed = 0
    with mailer.smtp_from_env() as smtp:
        for d in pending:
            try:
                smtp.send_message(mailer.build_message(d, pdfs[d.number], company, sender, args.lang, args.bcc))
                log.add(d)  # logged right after each send, so a crash halfway never re-sends
                print(f"✓ sent {d.number} to {d.client_email}")
            except Exception as exc:  # keep going: one bad address must not block the others
                failed += 1
                print(f"✗ {d.number} to {d.client_email}: {exc}", file=sys.stderr)
    return 1 if failed else 0
