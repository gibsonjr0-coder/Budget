#!/usr/bin/env python3
"""
Parse Charles Schwab "Positions" CSV exports into structured holding rows.

Usage:
    python3 parse_schwab_positions.py <path-to-csv-or-folder> [--csv output.csv]

If given a folder, parses every Schwab positions CSV in it (other CSVs are skipped
by sniffing the preamble, so pointing this at a folder of bank exports is safe).

These live in Budget/Investments/, NOT Budget/Inbox/ -- see the note below on why
they are deliberately kept out of the ingest path.

WHY THIS IS NOT A ledger_engine.py SOURCE
-----------------------------------------
These exports are a point-in-time snapshot of HOLDINGS, not a list of transactions,
and they do not fit the SOURCES model at all:

  * There is no per-row date. The as-of date lives in the preamble line, not the rows.
  * Rows are positions (symbol/quantity/market value). Posting them to the Ledger as
    transactions would be meaningless and would double-count against real cash flows.
  * The header is on line 3, not line 1. ledger_engine reads line 1 to sniff the
    header, so it sees the preamble text and correctly reports "couldn't recognize" --
    it then leaves the file in Inbox/ untouched, which is why these have been
    accumulating there since 2026-07-18 rather than being ingested wrongly.

So this mirrors parse_gs_statement.py: a standalone reader for a non-transaction
source, kept out of the Ledger until there is somewhere meaningful to put it.

File shape:
    line 0  "Positions for account <Account Name> ...<last3> as of <TIME> ET, YYYY/MM/DD"
    line 1  (blank)
    line 2  header row
    line 3+ one row per holding
    ...     "Cash & Cash Investments" row
    last    "Positions Total" row
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from pathlib import Path

PREAMBLE = re.compile(
    r"Positions for account\s+(?P<name>.+?)\s*\.\.\.(?P<last>\w+)\s+as of\s+"
    r"(?P<time>.+?)\s+ET,\s*(?P<date>[\d/]+)",
    re.I,
)

# Rows that summarise rather than describe a holding.
CASH_LABEL = "cash & cash investments"
TOTAL_LABEL = "positions total"

HOLDING_COLUMNS = [
    "source_file", "account_name", "account_last3", "as_of",
    "symbol", "description", "quantity", "price", "market_value",
    "cost_basis", "gain_loss_dollar", "gain_loss_pct", "pct_of_account",
    "dividend_yield", "asset_type",
]


def money(val: str) -> float | None:
    """'$1,234.56' / '-$12.00' / '--' / '' -> float or None."""
    if val is None:
        return None
    s = val.strip().replace("$", "").replace(",", "").replace("%", "")
    if s in ("", "--", "-", "N/A"):
        return None
    neg = s.startswith("-")
    s = s.lstrip("-+")
    try:
        out = float(s)
    except ValueError:
        return None
    return -out if neg else out


def parse_positions(path: Path) -> dict:
    rows = list(csv.reader(path.read_text(errors="replace").splitlines()))
    if not rows:
        raise ValueError(f"{path.name}: file is empty.")

    m = PREAMBLE.search(rows[0][0] if rows[0] else "")
    if not m:
        raise ValueError(
            f"{path.name}: no 'Positions for account ... as of ...' preamble on line 1 "
            "-- not a Schwab positions export (or the format changed)."
        )

    # Locate the header row (Schwab puts a blank line between preamble and header).
    hdr_idx = next((i for i, r in enumerate(rows) if r and r[0].strip() == "Symbol"), None)
    if hdr_idx is None:
        raise ValueError(f"{path.name}: couldn't find the 'Symbol' header row.")
    header = [c.strip() for c in rows[hdr_idx]]

    def col(name: str) -> int | None:
        for i, c in enumerate(header):
            if c.lower().startswith(name.lower()):
                return i
        return None

    idx = {
        "symbol": col("Symbol"), "description": col("Description"),
        "quantity": col("Qty"), "price": col("Price"),
        "market_value": col("Mkt Val"), "cost_basis": col("Cost Basis"),
        "gain_loss_pct": col("Gain %"), "gain_loss_dollar": col("Gain $"),
        "pct_of_account": col("% of Acct"), "dividend_yield": col("Div Yld"),
        "asset_type": col("Asset Type"),
    }

    def get(row, key):
        i = idx[key]
        return row[i] if i is not None and i < len(row) else ""

    holdings, cash, total = [], None, None
    for row in rows[hdr_idx + 1:]:
        if not row or not row[0].strip():
            continue
        label = row[0].strip().lower()
        if label == TOTAL_LABEL:
            total = {
                "market_value": money(get(row, "market_value")),
                "cost_basis": money(get(row, "cost_basis")),
                "gain_loss_dollar": money(get(row, "gain_loss_dollar")),
                "gain_loss_pct": money(get(row, "gain_loss_pct")),
            }
            continue
        if label == CASH_LABEL:
            cash = money(get(row, "market_value"))
            continue
        holdings.append({
            "symbol": row[0].strip(),
            "description": get(row, "description").strip(),
            "quantity": money(get(row, "quantity")),
            "price": money(get(row, "price")),
            "market_value": money(get(row, "market_value")),
            "cost_basis": money(get(row, "cost_basis")),
            "gain_loss_dollar": money(get(row, "gain_loss_dollar")),
            "gain_loss_pct": money(get(row, "gain_loss_pct")),
            "pct_of_account": money(get(row, "pct_of_account")),
            "dividend_yield": money(get(row, "dividend_yield")),
            "asset_type": get(row, "asset_type").strip(),
        })

    if not holdings and cash is None:
        raise ValueError(f"{path.name}: parsed 0 holdings -- layout may have changed.")

    return {
        "source_file": path.name,
        "account_name": m.group("name").strip(),
        "account_last3": m.group("last"),
        "as_of": m.group("date").replace("/", "-"),
        "holdings": holdings,
        "cash": cash,
        "total": total or {},
    }


def is_schwab_positions(path: Path) -> bool:
    """Cheap sniff so a folder scan skips bank transaction CSVs."""
    try:
        with path.open(errors="replace") as fh:
            return bool(PREAMBLE.search(fh.readline()))
    except OSError:
        return False


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("path", help="Schwab positions CSV, or a folder of them")
    ap.add_argument("--csv", default=None, help="Write/append one row per holding here")
    args = ap.parse_args()

    path = Path(args.path)
    if path.is_dir():
        files = sorted(p for p in path.glob("*.csv") if is_schwab_positions(p))
        if not files:
            print(f"No Schwab positions exports found in {path}", file=sys.stderr)
            return 1
    else:
        files = [path]

    parsed = []
    for f in files:
        try:
            parsed.append(parse_positions(f))
        except ValueError as e:
            print(f"SKIP: {e}", file=sys.stderr)

    for acct in parsed:
        invested = sum(h["market_value"] or 0 for h in acct["holdings"])
        print(f"\n{acct['account_name']} (...{acct['account_last3']})  as of {acct['as_of']}")
        print(f"  Source file:      {acct['source_file']}")
        print(f"  Holdings:         {len(acct['holdings'])}")
        print(f"  Invested value:   ${invested:,.2f}")
        if acct["cash"] is not None:
            print(f"  Cash & equiv:     ${acct['cash']:,.2f}")
        t = acct["total"]
        if t.get("market_value") is not None:
            print(f"  Positions total:  ${t['market_value']:,.2f}")
            # The export's own total is the cross-check that column mapping is right.
            drift = t["market_value"] - (invested + (acct["cash"] or 0))
            flag = "OK" if abs(drift) < 0.01 else f"MISMATCH ({drift:+,.2f})"
            print(f"  Reconciles:       {flag}")
        if t.get("gain_loss_dollar") is not None:
            print(f"  Unrealized gain:  ${t['gain_loss_dollar']:,.2f}")

    if args.csv and parsed:
        out_path = Path(args.csv)
        write_header = not out_path.exists()
        with out_path.open("a", newline="") as fh:
            w = csv.DictWriter(fh, fieldnames=HOLDING_COLUMNS)
            if write_header:
                w.writeheader()
            for acct in parsed:
                for h in acct["holdings"]:
                    w.writerow({
                        "source_file": acct["source_file"],
                        "account_name": acct["account_name"],
                        "account_last3": acct["account_last3"],
                        "as_of": acct["as_of"],
                        **h,
                    })
        n = sum(len(a["holdings"]) for a in parsed)
        print(f"\nWrote {n} holding row(s) to {out_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
