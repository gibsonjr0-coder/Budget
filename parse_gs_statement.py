#!/usr/bin/env python3
"""
Parse Goldman Sachs "GS Select Savings" / Private Bank Select monthly statement PDFs
into structured account-summary rows (balance + interest, not itemized transactions).

Usage:
    python3 parse_gs_statement.py <path-to-pdf-or-folder> [--csv output.csv]

If given a folder, parses every .pdf in it and appends one row per statement.
Designed to be pointed at Budget/Inbox/ (or a future Investments/Inbox/) alongside
the bank CSVs, so a monthly GS statement drop can be picked up the same way.
"""

import argparse
import csv
import re
import sys
from pathlib import Path

import pdfplumber

MONEY = r"\$?(-?[\d,]+\.\d{2})"

FIELDS = [
    ("statement_start", r"Statement Period\s*[\r\n]+.*?(\d{2}/\d{2}/\d{4}) to (\d{2}/\d{2}/\d{4})"),
    ("account_number", r"Account Number\s+(\d+)"),
    ("account_name", r"Account Name\s+(.+)"),
    ("beginning_balance", rf"Beginning Balance\s+{MONEY}"),
    ("deposits_and_credits", rf"Deposits and Other Credits\s+{MONEY}"),
    ("interest_paid", rf"Interest Paid\s+{MONEY}(?!.*Interest Paid this Year)"),
    ("withdrawals_and_debits", rf"Withdrawals and Other Debits\s+{MONEY}"),
    ("ending_balance", rf"Ending Balance\s+{MONEY}"),
    ("apy_earned", r"Annual Percentage Yield Earned\s+([\d.]+)%"),
    ("interest_earned_this_period", rf"Interest Earned this Period\s+{MONEY}"),
    ("interest_paid_this_year", rf"Interest Paid this Year\s+{MONEY}"),
]

OUT_COLUMNS = [
    "source_file", "institution", "account_name", "account_number",
    "statement_start", "statement_end", "month",
    "beginning_balance", "deposits_and_credits", "interest_paid",
    "withdrawals_and_debits", "ending_balance",
    "apy_earned", "interest_earned_this_period", "interest_paid_this_year",
]


def extract_text(pdf_path: Path) -> str:
    """Pull page-1 text with tight x_tolerance -- default tolerance collapses spaces
    in this statement's font (e.g. 'BeginningBalance'), which breaks the regexes below."""
    with pdfplumber.open(pdf_path) as pdf:
        return pdf.pages[0].extract_text(x_tolerance=1) or ""


def parse_statement(pdf_path: Path) -> dict:
    text = extract_text(pdf_path)

    if "GS SELECT SAVINGS" not in text.upper() and "GOLDMAN SACHS" not in text.upper():
        raise ValueError(
            f"{pdf_path.name}: doesn't look like a GS Select Savings statement "
            "(expected 'Goldman Sachs' / 'GS Select Savings' header). Skipped."
        )

    row = {"source_file": pdf_path.name, "institution": "Goldman Sachs - GS Select Savings"}

    m = re.search(FIELDS[0][1], text, re.DOTALL)
    if m:
        row["statement_start"], row["statement_end"] = m.group(1), m.group(2)
        # Month bucket = the statement's end date, matching how the Ledger buckets by month
        end_month = m.group(2).split("/")
        row["month"] = f"{end_month[2]}-{end_month[0]}"  # YYYY-MM
    else:
        row["statement_start"] = row["statement_end"] = row["month"] = None

    for key, pattern in FIELDS[1:]:
        mm = re.search(pattern, text)
        if not mm:
            row[key] = None
            continue
        val = mm.group(1)
        if key in ("account_number", "account_name", "apy_earned"):
            row[key] = val.strip()
        else:
            row[key] = float(val.replace(",", ""))

    missing = [k for k in ("beginning_balance", "ending_balance") if row.get(k) is None]
    if missing:
        raise ValueError(f"{pdf_path.name}: couldn't find required field(s) {missing} -- statement layout may have changed.")

    return row


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("path", help="PDF file or folder of PDFs")
    ap.add_argument("--csv", default=None, help="Write/append parsed rows to this CSV path")
    args = ap.parse_args()

    path = Path(args.path)
    pdfs = sorted(path.glob("*.pdf")) if path.is_dir() else [path]

    rows = []
    for pdf_path in pdfs:
        try:
            rows.append(parse_statement(pdf_path))
        except ValueError as e:
            print(f"SKIP: {e}", file=sys.stderr)

    for row in rows:
        print(f"\n{row['source_file']}  ({row['month']})")
        print(f"  Account:              {row['account_name']} (...{str(row['account_number'])[-4:]})")
        print(f"  Beginning balance:    ${row['beginning_balance']:,.2f}")
        print(f"  Deposits/credits:     ${row['deposits_and_credits']:,.2f}")
        print(f"  Interest paid:        ${row['interest_paid']:,.2f}  (APY {row['apy_earned']}%)")
        print(f"  Withdrawals/debits:   ${row['withdrawals_and_debits']:,.2f}")
        print(f"  Ending balance:       ${row['ending_balance']:,.2f}")
        print(f"  Interest paid YTD:    ${row['interest_paid_this_year']:,.2f}")

    if args.csv and rows:
        out_path = Path(args.csv)
        write_header = not out_path.exists()
        with out_path.open("a", newline="") as f:
            w = csv.DictWriter(f, fieldnames=OUT_COLUMNS)
            if write_header:
                w.writeheader()
            for row in rows:
                w.writerow(row)
        print(f"\nWrote {len(rows)} row(s) to {out_path}")


if __name__ == "__main__":
    main()
