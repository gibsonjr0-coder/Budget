#!/usr/bin/env python3
"""
Ledger engine — the heart of the budget.

Flow:  CSV files in Inbox/  →  Transactions_Raw (landing zone)  →  auto-categorize  →  Ledger (source of truth)

The LEDGER is the single source of truth. Everything else (dashboards, monthly tabs) will be
driven off the Ledger in later layers.

Usage:
    python ledger_engine.py --init            # Create a fresh Budget.xlsx (Ledger + Raw + Rules + Categories)
    python ledger_engine.py                   # Ingest any new CSVs from Inbox/ into Raw + Ledger
    python ledger_engine.py --recategorize    # Re-apply current CategoryRules to every Ledger row

Design notes:
- Transactions_Raw mirrors a Plaid-style export: transaction_id | date | name | merchant_name | amount | account | source | inserted_at
- transaction_id = "Account|YYYY-MM-DD|amount|NAME"  (stable dedupe key, matches J.R.'s prior file)
- Ledger columns: Date | Main Category | Sub-Category | Spend Location | Amount | Month | Source ID
  (Source ID is appended so re-runs never double-post; columns A–F match the prior file exactly.)
- Sign handling: bank exports are negative for purchases, positive for payments/refunds/deposits.
  Purchases (negative) are posted to the Ledger as POSITIVE spend.
  Inflows (positive: card payments, refunds, paychecks) are kept in Raw but NOT posted to the
  Ledger by default — income/transfers will be handled in a later layer. They're reported as "skipped".
"""

from __future__ import annotations

import argparse
import calendar
import os
import shutil
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# Data (workbook, Inbox/Archive/Backups) lives outside this repo on purpose — Budget.xlsx holds
# real account balances and transaction history, and this repo has a GitHub remote attached.
# Never move the data directory into the repo without a .gitignore that excludes it first.
# Override with BUDGET_DATA_DIR if this ever runs on a machine with a different layout.
SCRIPT_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get(
    "BUDGET_DATA_DIR",
    "/Users/jamesgibson/Documents/Claude/Projects/Budget",
))
WORKBOOK = DATA_DIR / "Budget.xlsx"
INBOX = DATA_DIR / "Inbox"
ARCHIVE = DATA_DIR / "Archive"
BACKUPS = DATA_DIR / "Backups"
MAX_BACKUPS = 60  # ~2 months of daily runs, or a year of weekly runs — plenty of rollback room


# ---------- Safety net: lock detection + auto-backup ----------
def is_locked(path: Path) -> Path | None:
    """Return the lock file's path if the workbook looks open in Excel/LibreOffice, else None.
    LibreOffice writes '.~lock.Budget.xlsx#' next to the file; Excel writes '~$Budget.xlsx'.
    Running the engine while the file is open risks a save conflict overwriting our changes
    (or the user's in-progress edits), so callers should abort rather than proceed."""
    candidates = [
        path.parent / f".~lock.{path.name}#",
        path.parent / f"~${path.name}",
    ]
    for c in candidates:
        if c.exists():
            return c
    return None


def backup_workbook(path: Path) -> Path | None:
    """Copy the workbook to Backups/ with a timestamp before any mutating run.
    Prunes down to the most recent MAX_BACKUPS so the folder doesn't grow unbounded.
    Returns the backup path, or None if there was nothing to back up yet (first-ever run)."""
    if not path.exists():
        return None
    BACKUPS.mkdir(exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    dest = BACKUPS / f"{path.stem}_{ts}{path.suffix}"
    shutil.copy2(path, dest)
    existing = sorted(BACKUPS.glob(f"{path.stem}_*{path.suffix}"))
    for stale in existing[:-MAX_BACKUPS]:
        stale.unlink()
    return dest


def guard_before_write():
    """Call at the top of any command that writes to WORKBOOK. Aborts the whole run
    (raises SystemExit) if the file appears open elsewhere; otherwise takes a backup first."""
    lock = is_locked(WORKBOOK)
    if lock:
        print(f"! {WORKBOOK.name} appears to be open in Excel/LibreOffice (found {lock.name}).")
        print("  Close the file first, then re-run — proceeding could overwrite unsaved edits "
              "or corrupt the workbook.")
        raise SystemExit(1)
    backup = backup_workbook(WORKBOOK)
    if backup:
        print(f"  (backup saved: Backups/{backup.name})")


# ---------- Styling ----------
FONT_NAME = "Aptos"
HEADER_FILL = PatternFill("solid", start_color="1F3864")
HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=11)
BODY_FONT = Font(name=FONT_NAME, size=11)
BODY_BOLD = Font(name=FONT_NAME, size=11, bold=True)
BAND_FILL = PatternFill("solid", start_color="F2F2F2")  # very light gray for banded sub rows
THIN = Side(border_style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
SECTION_SIDE = Side(border_style="medium", color="404040")  # bold-but-not-harsh section outline
DATE_FMT = "yyyy-mm-dd"
MONEY_FMT = '#,##0.00;(#,##0.00);"-"'

# ---------- J.R.'s taxonomy (Main Category -> Sub-Categories), used verbatim ----------
TAXONOMY = {
    "Giving": ["Tithe", "Organization Giving", "Other Giving Or Generousity"],
    "Saving": ["Emergency Fund", "House Saving", "Stella Saving", "Special Project Saving"],
    "Housing": ["Mortgage/Rent", "Property Tax", "Water", "Natural Gas", "Electricity", "Wifi",
                "Trash", "HOA", "Home Maintanence", "Home Projects", "New Home"],
    "Transportation": ["Gas", "Car Maintanence"],
    "Food": ["Groceries", "Restaurants", "Coffee Shops"],
    "Lifestyle": ["JR Phone", "Jules Phone", "JR Hair/Cosmetics", "Jules Hair/Cosmetics", "Spotify",
                  "Subscriptions", "Date Nights", "Gifts", "Entertainment", "Kids Clothes",
                  "Kids Toys/Books", "Kids Supplies", "Kids Activities", "Kids School", "Clothes",
                  "Travel", "Miscellaneous", "JR Fun Money", "Jules Fun Money"],
    "Health": ["Home Gym", "Medicine/Vitamins", "Dr Visits", "Counseling"],
    "Insurance": ["Auto Insurance", "Homeowners Insurance"],
    "Debt": ["Debt Payment"],
}

# ---------- Income taxonomy ----------
# Mirrors the spending taxonomy. Used to plan and track income in each month tab.
# One-off items (selling a car, side gig, refund) live under "Other" — user just enters a
# Planned amount on that row when planning the month.
INCOME_TAXONOMY = {
    "Salary":     ["JR Paycheck", "Jules Paycheck"],
    "Variable":   ["Commission", "Bonus"],
    "Investment": ["Dividend", "Interest", "Capital Gains"],
    "Other":      ["Side Hustle", "Sale of Asset", "Refund", "Gift", "Miscellaneous"],
}

# Seed income classification rules. Same matching as CategoryRules — uppercase substring,
# longest pattern tested first. Inflows that don't match any rule are left untagged
# and the user can add rules as new income sources appear.
CURATED_INCOME_RULES = [
    ("ALCON VISION LLC PAYROLL", "Salary", "JR Paycheck"),
    ("ALCON VISION LLC DIRECT-PAY", "Salary", "JR Paycheck"),  # Alcon also issues smaller reimbursement deposits
    ("ALCON VISION", "Salary", "JR Paycheck"),                 # Generic catch-all for any Alcon inflow
    ("ZELLE FROM", "Other", "Miscellaneous"),
]

# ---------- Rollover defaults ----------
# Subs that accumulate unused budget month-to-month. User can flip any in the Categories tab.
# Designed for sporadic/lumpy spending where waiting and saving makes sense.
ROLLOVER_DEFAULTS = {
    ("Lifestyle", "Clothes"), ("Lifestyle", "Travel"), ("Lifestyle", "Date Nights"),
    ("Lifestyle", "Gifts"), ("Lifestyle", "Entertainment"),
    ("Lifestyle", "JR Fun Money"), ("Lifestyle", "Jules Fun Money"),
    ("Lifestyle", "Kids Activities"), ("Lifestyle", "Kids School"),
    ("Housing", "Home Projects"), ("Housing", "Home Maintanence"), ("Housing", "New Home"),
    ("Housing", "Property Tax"),
    ("Saving", "Emergency Fund"), ("Saving", "House Saving"),
    ("Saving", "Stella Saving"), ("Saving", "Special Project Saving"),
    ("Transportation", "Car Maintanence"),
    ("Health", "Dr Visits"),
    ("Giving", "Other Giving Or Generousity"),
}

# ---------- Curated starter rules: (pattern, Main, Sub, default Spend Location) ----------
# Matched case-insensitively by "contains"; LONGER patterns are tested first so
# "COSTCO GAS" wins over "COSTCO". Refine freely in the CategoryRules tab.
CURATED_RULES = [
    # Giving
    ("WATERMARK", "Giving", "Tithe", "Watermark"),
    ("BUYAMBA", "Giving", "Organization Giving", "Buyamba"),
    # Saving
    ("STELLA SAVING", "Saving", "Stella Saving", "Stella Saving"),
    # Housing
    ("AT&T", "Housing", "Wifi", "AT&T"),
    ("ATT*", "Housing", "Wifi", "AT&T"),
    ("HOME DEPOT", "Housing", "Home Projects", "Home Depot"),
    ("JABOS ACE", "Housing", "Home Maintanence", "Ace Hardware"),
    ("ACE", "Housing", "Home Maintanence", "Ace Hardware"),
    ("MOSQUITO SQUAD", "Housing", "Home Maintanence", "Mosquito Squad"),
    # Transportation
    ("COSTCO GAS", "Transportation", "Gas", "Costco Gas"),
    ("SHELL", "Transportation", "Gas", "Shell"),
    ("EXXON", "Transportation", "Gas", "Exxon"),
    ("CIRCLE K", "Transportation", "Gas", "Circle K"),
    ("7-ELEVEN", "Transportation", "Gas", "7-Eleven"),
    ("QT", "Transportation", "Gas", "QuikTrip"),
    ("NTTA", "Transportation", "Car Maintanence", "NTTA Toll Tag"),
    ("TOLL", "Transportation", "Car Maintanence", "Toll"),
    ("OIL CHANGE", "Transportation", "Car Maintanence", "Oil Change"),
    ("BRIGHTWORKS CARWASH", "Transportation", "Car Maintanence", "Brightworks Carwash"),
    # Food - Groceries
    ("AMAZON WHOLE FOODS", "Food", "Groceries", "Amazon Whole Foods"),
    ("WHOLE FOODS", "Food", "Groceries", "Whole Foods"),
    ("WHOLEFDS", "Food", "Groceries", "Whole Foods"),
    ("TRADER JOE", "Food", "Groceries", "Trader Joe's"),
    ("CENTRAL MARKET", "Food", "Groceries", "Central Market"),
    ("ALBERTSONS", "Food", "Groceries", "Albertsons"),
    ("COSTCO", "Food", "Groceries", "Costco"),
    ("ARMAGH CREAMERY", "Food", "Groceries", "Armagh Creamery"),
    # Food - Coffee Shops
    ("STARBUCKS", "Food", "Coffee Shops", "Starbucks"),
    ("COMMON GROUNDS", "Food", "Coffee Shops", "Common Grounds"),
    ("ASCENSION", "Food", "Coffee Shops", "Ascension Coffee"),
    ("MARCHE BLEU", "Food", "Coffee Shops", "Marche Bleu"),
    ("TOWNES", "Food", "Coffee Shops", "Townes"),
    ("7 WEEKS COFFEE", "Food", "Coffee Shops", "7 Weeks Coffee"),
    # Food - Restaurants
    ("CHICK-FIL-A", "Food", "Restaurants", "Chick-fil-A"),
    ("CHICK FIL A", "Food", "Restaurants", "Chick-fil-A"),
    ("SALSA LIMON", "Food", "Restaurants", "Salsa Limon"),
    ("TORCHY", "Food", "Restaurants", "Torchy's Tacos"),
    ("JERSEY MIKE", "Food", "Restaurants", "Jersey Mike's"),
    ("PANERA", "Food", "Restaurants", "Panera Bread"),
    ("SHAKE SHACK", "Food", "Restaurants", "Shake Shack"),
    ("RODEO GOAT", "Food", "Restaurants", "Rodeo Goat"),
    ("I FRATELLI", "Food", "Restaurants", "I Fratelli Pizza"),
    ("SONIC", "Food", "Restaurants", "Sonic"),
    ("FIRST WATCH", "Food", "Restaurants", "First Watch"),
    ("LUNA GRILL", "Food", "Restaurants", "Luna Grill"),
    ("HURLEY HOUSE", "Food", "Restaurants", "Hurley House"),
    ("CANEROSSO", "Food", "Restaurants", "Cane Rosso"),
    ("EINSTEIN BROS", "Food", "Restaurants", "Einstein Bros Bagels"),
    ("KEKES", "Food", "Restaurants", "Keke's Breakfast Cafe"),
    ("CAVA", "Food", "Restaurants", "Cava"),
    ("DOORDASH", "Food", "Restaurants", "DoorDash"),
    # Health
    ("REP FITNESS", "Health", "Home Gym", "Rep Fitness"),
    ("TITAN FITNESS", "Health", "Home Gym", "Titan Fitness"),
    ("TRACTOR-SUPPLY", "Health", "Home Gym", "Tractor Supply"),
    ("AG1", "Health", "Medicine/Vitamins", "AG1"),
    ("MAMA NATURAL", "Health", "Medicine/Vitamins", "Mama Natural"),
    ("WES BAILEY", "Health", "Counseling", "Wes Bailey"),
    ("WALGREENS", "Health", "Medicine/Vitamins", "Walgreens"),
    # Lifestyle
    ("SPOTIFY", "Lifestyle", "Spotify", "Spotify"),
    ("APPLE.COM", "Lifestyle", "JR Phone", "Apple"),
    ("APPLE", "Lifestyle", "JR Phone", "Apple"),
    ("PRIME VIDEO", "Lifestyle", "Entertainment", "Prime Video"),
    ("GOOGLE", "Lifestyle", "Entertainment", "Google"),
    ("BOUNDLESS BARBERSH", "Lifestyle", "JR Hair/Cosmetics", "Boundless Barbershop"),
    ("VILLA NAIL", "Lifestyle", "Jules Hair/Cosmetics", "Villa Nail Salon"),
    ("FOSSIL CREEK", "Lifestyle", "JR Fun Money", "Fossil Creek"),
    ("LEONARD GOLF", "Lifestyle", "JR Fun Money", "Leonard Golf Links"),
    ("SKY CREEK RANCH GOL", "Lifestyle", "JR Fun Money", "Sky Creek Ranch Golf"),
    ("PECAN VALLEY GOLF", "Lifestyle", "JR Fun Money", "Pecan Valley Golf"),
    ("TEN THOUSAND", "Lifestyle", "JR Fun Money", "Ten Thousand"),
    ("LOOPY CASES", "Lifestyle", "Jules Fun Money", "Loopy Cases"),
    ("EVERYLIFE", "Lifestyle", "Kids Clothes", "EveryLife"),
    ("MAGNETIC ME", "Lifestyle", "Kids Clothes", "Magnetic Me"),
    ("SPANX", "Lifestyle", "Clothes", "Spanx"),
    ("TARGET", "Lifestyle", "Kids Toys/Books", "Target"),
    ("COSTCO MEMBERSHIP", "Lifestyle", "Miscellaneous", "Costco Membership"),
    ("UBER", "Lifestyle", "Miscellaneous", "Uber"),
    ("ETSY", "Lifestyle", "Gifts", "Etsy"),
    ("FORT WORTH ZOO", "Lifestyle", "Kids Activities", "Fort Worth Zoo"),
    ("FW BOTANIC GARDEN", "Lifestyle", "Entertainment", "FW Botanic Garden"),
    # Added 2026-05-28 from first misc-categorization pass with J.R.
    ("TARRANT COUNTY", "Housing", "Property Tax", "Tarrant County Tax"),
    ("DANCE WITH JOY", "Lifestyle", "Kids Activities", "Dance With Joy"),
    ("ROY POPE", "Food", "Groceries", "Roy Pope Grocery"),
    ("BRGHTWHL", "Lifestyle", "Kids Activities", "Brightwheel"),
    ("BRIGHTWHEEL", "Lifestyle", "Kids Activities", "Brightwheel"),
    ("FULLWELL", "Health", "Medicine/Vitamins", "FullWell Fertility"),
    ("LITTLE ENGLISH", "Lifestyle", "Kids Clothes", "Little English"),
    ("FIGS INC", "Lifestyle", "Clothes", "FIGS"),
    ("CRUNCHI", "Lifestyle", "Jules Hair/Cosmetics", "Crunchi"),
    ("VISUALEYES", "Health", "Dr Visits", "Visualeyes"),
    ("BRIGHTWORKS CAR WASH", "Transportation", "Car Maintanence", "Brightworks Car Wash"),
    ("JOHNSTON & MURPHY", "Lifestyle", "Clothes", "Johnston & Murphy"),
    ("FRAMEBRIDGE", "Housing", "Home Projects", "Framebridge"),
    ("MCGEEANDCO", "Housing", "Home Projects", "McGee & Co"),
    ("MCGEE CO", "Housing", "Home Projects", "McGee & Co"),
    ("ELIZABETH D", "Lifestyle", "Clothes", "Elizabeth D Designs"),
    ("COTERIE", "Lifestyle", "Clothes", "Coterie"),
    ("CHRISTY DAWN", "Lifestyle", "Clothes", "Christy Dawn"),
    ("RHONE", "Lifestyle", "Clothes", "Rhone"),
    ("LEARNING FRIENDS", "Lifestyle", "Kids School", "Learning Friends"),
    ("CATHERINE CARTIE", "Lifestyle", "Gifts", "Catherine Cartie"),
    ("CANDICE MAUDE", "Lifestyle", "Jules Hair/Cosmetics", "Candice Maude"),
    # Pass 2 (added 2026-05-28)
    ("MAKE WELLNESS", "Health", "Medicine/Vitamins", "Make Wellness"),
    ("URGENT CARE FOR KIDS", "Health", "Dr Visits", "Urgent Care for Kids"),
    ("MINTED", "Lifestyle", "Gifts", "Minted"),
    ("ROOT TWIG", "Lifestyle", "Kids Toys/Books", "Root & Twig"),
    ("ROOT AND TWIG", "Lifestyle", "Kids Toys/Books", "Root & Twig"),
    ("HIYA HEALTH", "Health", "Medicine/Vitamins", "Hiya Health"),
    ("CLEARLY FILTERED", "Housing", "Home Projects", "Clearly Filtered"),
    ("BAM BEAUTY BAR", "Lifestyle", "Jules Hair/Cosmetics", "Bam Beauty Bar"),
    ("TALIA FRAGRANCE", "Lifestyle", "Jules Hair/Cosmetics", "Talia Fragrance"),
    ("PAX & BENEFICIA", "Food", "Coffee Shops", "Pax & Beneficia"),
    ("PAX AND BENEFICIA", "Food", "Coffee Shops", "Pax & Beneficia"),
    ("BEAUFORTBONNET", "Lifestyle", "Kids Clothes", "Beaufort Bonnet Co"),
    ("BEAUFORT BONNET", "Lifestyle", "Kids Clothes", "Beaufort Bonnet Co"),
    ("SARAHS SILKS", "Lifestyle", "Kids Toys/Books", "Sarah's Silks"),
    ("SARAH'S SILKS", "Lifestyle", "Kids Toys/Books", "Sarah's Silks"),
    ("FEVER CANDLELIGHT", "Lifestyle", "Date Nights", "Fever Candlelight"),
    ("BALLARD DESIGNS", "Housing", "Home Projects", "Ballard Designs"),
    ("SAUCONY", "Lifestyle", "Clothes", "Saucony"),
    ("MERAKI", "Food", "Restaurants", "Meraki"),
    ("LOWE'S", "Housing", "Home Projects", "Lowe's"),
    ("LOWES", "Housing", "Home Projects", "Lowe's"),
    ("TERRY BLACK", "Food", "Restaurants", "Terry Black's BBQ"),
    ("AMC", "Lifestyle", "Entertainment", "AMC"),
    ("SHINE PEDIATR", "Health", "Dr Visits", "Shine Pediatrics"),
    ("TCU FLORIST", "Lifestyle", "Gifts", "TCU Florist"),
    ("ADVANTAGE CREDIT", "Housing", "New Home", "Advantage Credit"),
    ("SARAH WRITES IN INK", "Lifestyle", "Gifts", "Sarah Writes in Ink"),
    ("LITTLE PAPER KIDS", "Lifestyle", "Kids Toys/Books", "Little Paper Kids"),
    ("BAYBALA", "Lifestyle", "Kids Clothes", "Baybala"),
    ("LIQUOR LIBRARY", "Lifestyle", "Gifts", "Liquor Library"),
    # Pass 3 (added 2026-05-28)
    ("SHINE PEDIA", "Health", "Dr Visits", "Shine Pediatrics"),
    ("CHIPOTLE", "Food", "Restaurants", "Chipotle"),
    ("THE WORTHY CO", "Lifestyle", "Clothes", "The Worthy Co"),
    ("HOLLIS BAKER", "Housing", "Home Projects", "Hollis Baker"),
    ("LE MARGOT", "Food", "Restaurants", "Le Margot"),
    ("DFW PREBOOK", "Lifestyle", "Travel", "DFW Parking"),
    ("OVER THE RAINBOW DANCE", "Lifestyle", "Kids Activities", "Over the Rainbow Dance"),
    ("SUMMER MOON", "Food", "Coffee Shops", "Summer Moon"),
    ("BISBY KIDS", "Lifestyle", "Kids Clothes", "Bisby Kids"),
    ("ZOLIS", "Food", "Restaurants", "Zoli's NY Pizza"),
    ("18.21 MAN", "Lifestyle", "JR Hair/Cosmetics", "18.21 Man Made"),
    ("18 21 MAN", "Lifestyle", "JR Hair/Cosmetics", "18.21 Man Made"),
    ("NUNONA", "Lifestyle", "Kids Clothes", "Nunona"),
    ("RHODE SKIN", "Lifestyle", "Jules Hair/Cosmetics", "Rhode Skin"),
    ("DAN'S BAGELS", "Food", "Restaurants", "Dan's Bagels"),
    ("DANS BAGELS", "Food", "Restaurants", "Dan's Bagels"),
    ("NOMAKEUPMAKEUP", "Lifestyle", "Jules Hair/Cosmetics", "No Makeup Makeup"),
    ("OLLIEJAY", "Lifestyle", "Kids Clothes", "OllieJay"),
    ("WENATAL", "Health", "Medicine/Vitamins", "WeNatal"),
    ("SALSALIMON", "Food", "Restaurants", "SalsaLimon"),
    ("TRI CHILD NUTRITION", "Health", "Medicine/Vitamins", "Tri Child Nutrition"),
    ("OPENAI", "Lifestyle", "Subscriptions", "OpenAI / ChatGPT"),
    ("CHATGPT", "Lifestyle", "Subscriptions", "OpenAI / ChatGPT"),
    ("WORLDVENTURE", "Giving", "Organization Giving", "WorldVenture"),
    # Amazon-specific
    ("AMAZON FRESH ORDER", "Food", "Groceries", "Amazon Groceries"),
    ("AMAZON:", "Lifestyle", "Miscellaneous", "Amazon"),  # default for non-grocery Amazon items
    # Pass 4 — Amazon product brand rules (Kids Supplies sub added this pass)
    ("PHILIPS NORELCO", "Lifestyle", "JR Hair/Cosmetics", "Philips Norelco"),
    ("THE HONEST COMPANY", "Lifestyle", "Kids Supplies", "Honest Company"),
    ("BATHORIUM", "Lifestyle", "Kids Supplies", "Bathorium"),
    ("NATIVE SHOES", "Lifestyle", "Kids Clothes", "Native Shoes"),
    ("NOODLE & BOO", "Lifestyle", "Kids Supplies", "Noodle & Boo"),
    ("NOODLE AND BOO", "Lifestyle", "Kids Supplies", "Noodle & Boo"),
    ("TUBBY TODD", "Health", "Medicine/Vitamins", "Tubby Todd"),
    ("SPORTS RESEARCH", "Health", "Medicine/Vitamins", "Sports Research"),
    ("NUTRICOST", "Health", "Medicine/Vitamins", "Nutricost"),
    ("MISSION MIGHTY ME", "Food", "Groceries", "Mission Mighty Me"),
    ("ANGELINA BALLERINA", "Lifestyle", "Kids Toys/Books", "Angelina Ballerina"),
    ("SUMMER FRIDAYS", "Lifestyle", "Jules Hair/Cosmetics", "Summer Fridays"),
    ("BLUELAND", "Housing", "Home Maintanence", "Blueland"),
    ("BOIRON", "Health", "Medicine/Vitamins", "Boiron"),
    ("IN COMMON", "Lifestyle", "Jules Hair/Cosmetics", "In Common"),
    ("BARNUM", "Food", "Groceries", "Barnum's"),
    ("FELIX & FLORA", "Lifestyle", "Kids Clothes", "Felix & Flora"),
    ("DOTERRA", "Health", "Medicine/Vitamins", "doTERRA"),
]


# ---------- Source registry ----------
# Each CSV file is matched to one of these sources by FILENAME hint + HEADER signature.
# This is what makes the engine resilient to schema drift: if a bank renames a column or
# changes the file shape, we update one entry here — not the parser.
#
# Per-source fields:
#   name              -> human label written to Raw "account" column
#   filename_hints    -> lowercase substrings to look for in the filename (helps disambiguate
#                        when two sources share a header signature, e.g. WF Checking vs WF CC)
#   header_signature  -> lowercase header tokens that must ALL be present in row 1
#                        (empty means headerless / positional layout — see Wells Fargo classic)
#   headerless        -> True for old WF format (no header row at all)
#   date_col / desc_col / amount_col -> which header (or positional index) to read
#   purchase_sign     -> "negative": negative amounts = purchases (checking, WF CC)
#                        "positive": positive amounts = purchases (Discover CC statement)
#   kind              -> "checking": opposite-sign rows are inflows (held in Raw, not Ledger)
#                        "credit_card": opposite-sign non-transfer rows are refunds (post NEGATIVE to Ledger)
#   transfer_patterns -> uppercase substrings; matches are treated as transfers/CC payments
#                        and never posted to the Ledger (avoids double-counting)
SOURCES = [
    {
        "name": "Wells Fargo Checking",
        "filename_hints": ["wf_checking", "wf-checking", "wfchecking", "wells fargo checking",
                           "wf checking", "checking"],
        "header_signature": ["date", "description", "amount", "check #", "status"],
        "headerless": False,
        "date_col": "date",
        "desc_col": "description",
        "amount_col": "amount",
        "purchase_sign": "negative",
        "kind": "checking",
        "transfer_patterns": [
            # CC payments out of checking
            "DISCOVER         E-PAYMENT", "DISCOVER E-PAYMENT",
            "CITI AUTOPAY", "CITI CARD ONLINE",
            "CHASE CREDIT CRD AUTOPAY", "CHASE CREDIT CRD",
            "AMEX EPAYMENT", "AMERICAN EXPRESS",
            "COSTCO ANYWHERE", "COSTCO CITI",
            "BARCLAYCARD",
            # Internal transfers (own accounts, savings, CC)
            "ONLINE TRANSFER REF",
            "MOBILE TRANSFER",
            "WELLS FARGO ACTIVE CASH",
            "WF EPP PAYMENT",
            # Person-to-person money flow — J.R. treats these as "leave off" since they're
            # social splits / friend reimbursements, not budget categories.
            "VENMO",
            "PAYPAL",
        ],
    },
    {
        "name": "Wells Fargo Credit Card",
        "filename_hints": ["wf_credit", "wf-credit", "wf_creditcard", "wfcreditcard",
                           "wf credit", "wells fargo credit", "active cash"],
        "header_signature": ["date", "description", "amount", "check #", "status"],
        "headerless": False,
        "date_col": "date",
        "desc_col": "description",
        "amount_col": "amount",
        "purchase_sign": "negative",
        "kind": "credit_card",
        "transfer_patterns": [
            "ONLINE PAYMENT THANK YOU",
            "AUTOMATIC PAYMENT THANK YOU",
            "MOBILE PAYMENT THANK YOU",
            "PAYMENT - THANK YOU",
            # Same person-to-person exclusion as on checking
            "VENMO",
            "PAYPAL",
        ],
    },
    {
        "name": "Discover",
        "filename_hints": ["discover"],
        "header_signature": ["trans. date", "post date", "description", "amount", "category"],
        "headerless": False,
        "date_col": "trans. date",
        "desc_col": "description",
        "amount_col": "amount",
        "purchase_sign": "positive",
        "kind": "credit_card",
        "transfer_patterns": [
            "INTERNET PAYMENT - THANK YOU",
            "INTERNET PAYMENT THANK YOU",
            "DIRECTPAY",
            "AUTOMATIC PAYMENT",
            "ONLINE PAYMENT",
            "MOBILE PAYMENT",
            "VENMO",
            "PAYPAL",
        ],
    },
    {
        "name": "Costco Citi",
        "filename_hints": ["costco", "citi"],
        "header_signature": ["status", "date", "description", "debit", "credit", "member name"],
        "headerless": False,
        "date_col": "date",
        "desc_col": "description",
        # Citi splits amounts into two columns: Debit (purchases, positive) + Credit (payments,
        # negative). The parser combines them into a single signed amount.
        "debit_col": "debit",
        "credit_col": "credit",
        "purchase_sign": "positive",
        "kind": "credit_card",
        "transfer_patterns": [
            "AUTOPAY",
            "AUTO-PMT",
            "AUTO PMT",
            "PAYMENT THANK YOU",
            "PAYMENT - THANK YOU",
            "ONLINE PAYMENT",
            "VENMO",
            "PAYPAL",
        ],
    },
    # ---- Amazon from Privacy Central ----
    # J.R. uses the Amazon Chase card and is intentionally NOT ingesting that card's CSV,
    # so the Amazon CSV is the sole source of truth for Amazon spend (no double-count).
    # Custom parser handles three Amazon-specific things:
    #   1) Filter Shipping Address to J.R.'s house (account is shared with family).
    #   2) Group grocery orders (shipping option scheduled/pickup) to ONE row per Order ID,
    #      using Shipment Item Subtotal — Amazon repeats it on every line of an order.
    #   3) Non-grocery orders: emit one row per line item using Total Amount (per-line, already
    #      net of tax/shipping/discount allocation), so the engine's rules can categorize by product.
    {
        "name": "Amazon",
        "filename_hints": ["amazon", "order history", "retail.orderhistory"],
        "header_signature": ["asin", "order date", "order id", "product name",
                              "shipping address", "total amount"],
        "headerless": False,
        "purchase_sign": "positive",        # All Amazon rows we keep are purchases
        "kind": "credit_card",              # Refunds (if any) post negative
        "custom_parser": "amazon",
        "shipping_address_filter": "3410 WESTCLIFF",
        "earliest_date": "2026-01-01",      # Match Ledger window — historical Amazon won't be ingested
        "transfer_patterns": [],
    },
]


def detect_source(csv_path: Path, header_row: list) -> dict | None:
    """Pick a SOURCES entry by header signature + filename hints. Returns None if nothing matches.
    Header tiebreak: when two sources share a header signature, the filename hint decides."""
    fname = csv_path.stem.lower()
    header_norm = [str(c or "").strip().lower() for c in header_row]
    header_set = set(header_norm)
    scored = []
    for src in SOURCES:
        sig = [s.lower() for s in src.get("header_signature", [])]
        sig_match = bool(sig) and set(sig) <= header_set
        hint_hits = sum(1 for h in src.get("filename_hints", []) if h in fname)
        if not sig_match and not hint_hits:
            continue
        # Header signature is the strong signal (10pts); filename hint disambiguates (1pt each).
        score = (10 if sig_match else 0) + hint_hits
        scored.append((score, src))
    if not scored:
        return None
    scored.sort(key=lambda x: -x[0])
    return scored[0][1]


# ---------- Workbook construction ----------
def _style_header(ws, ncols, row=1):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER


def build_workbook(path: Path):
    wb = Workbook()
    wb.remove(wb.active)

    # --- Ledger (source of truth) ---
    led = wb.create_sheet("Ledger")
    led.append(["Date", "Main Category", "Sub-Category", "Spend Location", "Amount", "Month", "Source ID"])
    _style_header(led, 7)
    widths = {"A": 12, "B": 16, "C": 22, "D": 30, "E": 12, "F": 8, "G": 42}
    for col, w in widths.items():
        led.column_dimensions[col].width = w
    led.freeze_panes = "A2"

    # --- Transactions_Raw (landing zone) ---
    raw = wb.create_sheet("Transactions_Raw")
    raw.append(["transaction_id", "date", "name", "merchant_name", "amount", "account",
                "source", "inserted_at", "txn_type", "income_type", "income_source"])
    _style_header(raw, 11)
    for col, w in {"A": 40, "B": 12, "C": 38, "D": 38, "E": 12, "F": 22,
                   "G": 18, "H": 20, "I": 12, "J": 14, "K": 18}.items():
        raw.column_dimensions[col].width = w
    raw.freeze_panes = "A2"

    # --- CategoryRules ---
    cr = wb.create_sheet("CategoryRules")
    cr.append(["pattern", "Main Category", "Sub-Category", "Spend Location"])
    _style_header(cr, 4)
    for pat, main, sub, loc in CURATED_RULES:
        cr.append([pat, main, sub, loc])
    for col, w in {"A": 28, "B": 16, "C": 22, "D": 26}.items():
        cr.column_dimensions[col].width = w
    cr.freeze_panes = "A2"

    # --- Categories (Main | Sub | Rollover) ---
    # Rollover=TRUE means unused budget in this Sub accumulates month-to-month
    # (shown as "Rolled Over" on the month tab). Default is FALSE except for
    # the sporadic-spend subs flagged in ROLLOVER_DEFAULTS.
    cat = wb.create_sheet("Categories")
    cat.append(["Main Category", "Sub-Category", "Rollover"])
    _style_header(cat, 3)
    for main, subs in TAXONOMY.items():
        for sub in subs:
            cat.append([main, sub, (main, sub) in ROLLOVER_DEFAULTS])
    cat.column_dimensions["A"].width = 18
    cat.column_dimensions["B"].width = 28
    cat.column_dimensions["C"].width = 11
    cat.freeze_panes = "A2"

    # --- IncomeRules (pattern | Income Type | Income Source) ---
    ir = wb.create_sheet("IncomeRules")
    ir.append(["pattern", "Income Type", "Income Source"])
    _style_header(ir, 3)
    for pat, t, s in CURATED_INCOME_RULES:
        ir.append([pat, t, s])
    for col, w in {"A": 32, "B": 14, "C": 18}.items():
        ir.column_dimensions[col].width = w
    ir.freeze_panes = "A2"

    # Data validation: Main Category dropdown on Ledger col B (list of unique mains)
    mains = list(TAXONOMY.keys())
    dv_main = DataValidation(type="list", formula1='"' + ",".join(mains) + '"', allow_blank=True)
    led.add_data_validation(dv_main)
    dv_main.add(f"B2:B2000")

    wb.save(path)


# ---------- CSV parsing ----------
def _parse_amazon(csv_path: Path, source: dict):
    """Amazon Privacy Central export — custom shaping.
    Filters by shipping address, dedupes grocery orders (one row per Order ID using
    Shipment Item Subtotal), and emits non-grocery orders per line item using Total Amount.
    Adds a synthetic name prefix so categorization rules can target Amazon groceries vs items."""
    addr_filter = source["shipping_address_filter"].upper()
    earliest = pd.Timestamp(source.get("earliest_date", "1900-01-01"))
    df = pd.read_csv(csv_path, dtype=str, keep_default_na=False)
    df.columns = [c.strip().lower() for c in df.columns]
    needed = ["order id", "order date", "shipping address", "shipping option",
              "product name", "shipment item subtotal", "total amount"]
    missing = [c for c in needed if c not in df.columns]
    if missing:
        print(f"  ! Amazon CSV missing columns: {missing}. Found: {list(df.columns)}")
        return pd.DataFrame()

    df["shipping address"] = df["shipping address"].astype(str)
    df["order date_dt"] = pd.to_datetime(df["order date"], errors="coerce", utc=True).dt.tz_localize(None)
    df = df[df["shipping address"].str.upper().str.contains(addr_filter, na=False)]
    df = df[df["order date_dt"] >= earliest]
    if df.empty:
        print(f"  ! Amazon: no rows match address filter '{addr_filter}' since {earliest.date()}.")
        return pd.DataFrame()

    df["shipping option"] = df["shipping option"].fillna("").astype(str).str.lower()
    df["line_total"] = pd.to_numeric(df["total amount"], errors="coerce").fillna(0)

    # Identify grocery orders: any line of the order has shipping option scheduled/pickup
    is_grocery_line = df["shipping option"].str.contains("scheduled|pickup", regex=True, na=False)
    grocery_order_ids = set(df.loc[is_grocery_line, "order id"].unique())

    out_rows = []
    # 1) Grocery orders: group by Order ID, one Ledger row per order, amount = sum of Total Amount
    #    across all lines (which already includes per-line tax/shipping/discount allocation).
    #    Note: J.R. flagged that "Shipment Item Subtotal" is repeated per line and warned about
    #    deduping. We avoid that column entirely — Total Amount is per-line and sums correctly.
    for oid in grocery_order_ids:
        grp = df[df["order id"] == oid]
        total = round(float(grp["line_total"].sum()), 2)
        if total <= 0:
            continue
        first = grp.iloc[0]
        out_rows.append({
            "date": first["order date_dt"],
            "name": f"AMAZON FRESH ORDER {oid}",
            "amount": total,
            "account": source["name"],
        })

    # 2) Non-grocery orders: emit per-line items so rules can categorize by product.
    non_groc = df[~df["order id"].isin(grocery_order_ids)]
    for _, r in non_groc.iterrows():
        amt = float(r["line_total"])
        if amt == 0:
            continue
        product = str(r["product name"]).strip()[:70]
        out_rows.append({
            "date": r["order date_dt"],
            "name": f"AMAZON: {product} [{r['order id']}]",
            "amount": round(amt, 2),
            "account": source["name"],
        })

    if not out_rows:
        return pd.DataFrame()
    return pd.DataFrame(out_rows).dropna(subset=["date"]).reset_index(drop=True)


def parse_csv(csv_path: Path):
    """Detect the source, normalize to (date, name, amount, account), and return (df, source_dict).
    Returns (empty_df, None) if no SOURCES entry matches — caller leaves the file in Inbox/
    so J.R. can update the source registry instead of losing data."""
    # Peek the first line to read the header for source detection.
    try:
        with open(csv_path, "r", newline="", encoding="utf-8-sig") as fh:
            first_line = fh.readline().strip()
    except Exception as e:
        print(f"  ! Could not read {csv_path.name}: {e}")
        return pd.DataFrame(), None

    import csv as _csv
    header_cells = next(_csv.reader([first_line])) if first_line else []
    source = detect_source(csv_path, header_cells)

    if source is None:
        known = ", ".join(s["name"] for s in SOURCES)
        print(f"  ! Couldn't recognize {csv_path.name}.")
        print(f"      Header I saw:    {header_cells}")
        print(f"      Known sources:   {known}")
        print(f"      Fix: either rename the file (filename hints) or update SOURCES "
              f"in ledger_engine.py.")
        print(f"      Leaving file in Inbox/ untouched.")
        return pd.DataFrame(), None

    # Sources with a custom parser handle their own shape (e.g. Amazon).
    if source.get("custom_parser") == "amazon":
        out = _parse_amazon(csv_path, source)
        if out.empty:
            return pd.DataFrame(), None
        return out, source

    # Read the full file using the source's expected layout.
    try:
        if source.get("headerless"):
            df = pd.read_csv(csv_path, dtype=str, keep_default_na=False, header=None)
        else:
            df = pd.read_csv(csv_path, dtype=str, keep_default_na=False)
            df.columns = [str(c).strip().lower() for c in df.columns]
    except Exception as e:
        print(f"  ! Could not read {csv_path.name}: {e}")
        return pd.DataFrame(), None

    date_col = source["date_col"]
    desc_col = source["desc_col"]
    amt_col = source.get("amount_col")
    debit_col = source.get("debit_col")
    credit_col = source.get("credit_col")

    if not source.get("headerless"):
        required = [date_col, desc_col]
        if amt_col:
            required.append(amt_col)
        if debit_col:
            required.append(debit_col)
        if credit_col:
            required.append(credit_col)
        missing = [c for c in required if c not in df.columns]
        if missing:
            print(f"  ! {csv_path.name} matched source '{source['name']}' but is missing "
                  f"expected columns: {missing}. Found: {list(df.columns)}")
            return pd.DataFrame(), None

    def _money(series):
        return pd.to_numeric(
            series.astype(str)
                  .str.replace("$", "", regex=False)
                  .str.replace(",", "", regex=False)
                  .replace("", "0"),
            errors="coerce").fillna(0)

    if amt_col:
        amount = _money(df[amt_col])
    elif debit_col and credit_col:
        # Citi-style split: Debit holds purchases (positive), Credit holds payments (negative).
        # Combine into a single signed amount column.
        amount = _money(df[debit_col]) + _money(df[credit_col])
    else:
        print(f"  ! Source '{source['name']}' has no amount_col or debit/credit_col configured.")
        return pd.DataFrame(), None

    out = pd.DataFrame({
        "date": pd.to_datetime(df[date_col], errors="coerce"),
        "name": df[desc_col].astype(str).str.strip(),
        "amount": amount,
        "account": source["name"],
    })
    # Drop rows where date or amount didn't parse, and rows where amount is exactly 0
    # (the Citi format produces 0-rows for blank-blank lines).
    out = out[(out["amount"] != 0)].dropna(subset=["date"]).reset_index(drop=True)
    if out.empty:
        print(f"  ! {csv_path.name} matched '{source['name']}' but parsed 0 valid rows.")
        return pd.DataFrame(), None
    return out, source


def make_txn_id(account, d, amount, name) -> str:
    return f"{account}|{pd.Timestamp(d).strftime('%Y-%m-%d')}|{round(float(amount), 2)}|{str(name).strip().upper()}"


# ---------- Categorization ----------
def load_rules(path: Path):
    wb = load_workbook(path, read_only=True, data_only=True)
    rules = []
    if "CategoryRules" in wb.sheetnames:
        for row in wb["CategoryRules"].iter_rows(min_row=2, values_only=True):
            if row and row[0]:
                rules.append((str(row[0]).strip().upper(), row[1], row[2], row[3]))
    wb.close()
    # longest pattern first so specific beats general
    rules.sort(key=lambda r: len(r[0]), reverse=True)
    return rules


def load_income_rules(path: Path):
    """Load IncomeRules from workbook, longest pattern first (so specific beats general)."""
    wb = load_workbook(path, read_only=True, data_only=True)
    rules = []
    if "IncomeRules" in wb.sheetnames:
        for row in wb["IncomeRules"].iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            pat = str(row[0]).upper().strip()
            t = str(row[1] or "").strip()
            s = str(row[2] or "").strip()
            if pat:
                rules.append((pat, t, s))
    rules.sort(key=lambda r: -len(r[0]))
    return rules


def classify_income(name: str, rules):
    """Match inflow against IncomeRules. Returns (income_type, income_source) or ('', '')."""
    up = (name or "").upper().replace("*", " ").replace("/", " ").replace("_", " ")
    up = " ".join(up.split())
    for pat, t, s in rules:
        if pat and pat in up:
            return t, s
    return "", ""


def categorize(name: str, rules):
    """Return (Main, Sub, Location, matched) where matched=True iff a rule fired.
    When no rule matches, returns the default Lifestyle/Miscellaneous bucket and matched=False
    so callers can choose to preserve a manual override instead of overwriting.

    Matching normalizes common separator chars to spaces, so patterns like
    "FEVER CANDLELIGHT" match raw descriptions like "Fever*Candlelight" (Shopify/Toast style)."""
    up = (name or "").upper()
    norm = up.replace("*", " ").replace("/", " ").replace("_", " ")
    norm = " ".join(norm.split())  # collapse repeated spaces
    for pat, main, sub, loc in rules:
        if pat and pat in norm:
            return main, sub, loc, True
    return "Lifestyle", "Miscellaneous", (name or "").title()[:40], False


# ---------- Ingestion ----------
def existing_ids(path: Path, sheet: str, id_col: int):
    wb = load_workbook(path, read_only=True, data_only=True)
    ids = set()
    if sheet in wb.sheetnames:
        for row in wb[sheet].iter_rows(min_row=2, values_only=True):
            if row and len(row) >= id_col and row[id_col - 1]:
                ids.add(str(row[id_col - 1]))
    wb.close()
    return ids


def first_empty_row(ws, key_col=1):
    r = 2
    while ws.cell(row=r, column=key_col).value not in (None, ""):
        r += 1
    return r


def classify_row(amount: float, name: str, source: dict) -> str:
    """Return one of: 'transfer', 'purchase', 'refund', 'inflow'.
    'transfer'  -> Raw only (CC payment or internal transfer; avoids double-counting)
    'purchase'  -> Raw + Ledger (positive spend)
    'refund'    -> Raw + Ledger (NEGATIVE spend, reduces the category total)
    'inflow'    -> Raw only (paycheck, deposit, Zelle in, etc.)"""
    upper = (name or "").upper()
    if any(p.upper() in upper for p in source.get("transfer_patterns", [])):
        return "transfer"
    purchase_is_negative = source.get("purchase_sign", "negative") == "negative"
    is_purchase_sign = (amount < 0) if purchase_is_negative else (amount > 0)
    if is_purchase_sign:
        return "purchase"
    # Opposite sign, not flagged as transfer.
    return "refund" if source.get("kind") == "credit_card" else "inflow"


def ingest():
    INBOX.mkdir(exist_ok=True)
    ARCHIVE.mkdir(exist_ok=True)
    # Case-insensitive: some banks export as .CSV (capital), others .csv
    csvs = sorted({p for p in INBOX.iterdir()
                   if p.is_file() and p.suffix.lower() == ".csv"})
    if not csvs:
        print("No CSVs in Inbox/ — nothing to ingest.")
        return

    rules = load_rules(WORKBOOK)
    income_rules = load_income_rules(WORKBOOK)
    raw_ids = existing_ids(WORKBOOK, "Transactions_Raw", 1)
    ledger_ids = existing_ids(WORKBOOK, "Ledger", 7)

    wb = load_workbook(WORKBOOK)
    raw_ws = wb["Transactions_Raw"]
    led_ws = wb["Ledger"]
    raw_row = first_empty_row(raw_ws, 1)
    led_row = first_empty_row(led_ws, 1)

    now = datetime.now()
    totals = {"raw": 0, "led": 0, "dup": 0,
              "purchase": 0, "refund": 0, "transfer": 0, "inflow": 0}
    per_file = []

    for csv in csvs:
        df, source = parse_csv(csv)
        if df.empty or source is None:
            per_file.append((csv.name, "unrecognized", 0, 0, 0, {}))
            continue
        f_raw = f_led = f_dup = 0
        f_kinds = {"purchase": 0, "refund": 0, "transfer": 0, "inflow": 0}
        for _, r in df.iterrows():
            d = r["date"]
            name = str(r["name"]).strip()
            amt = float(r["amount"])
            acct = str(r["account"]).strip()
            tid = make_txn_id(acct, d, amt, name)
            if tid in raw_ids:
                f_dup += 1
                continue
            raw_ids.add(tid)
            txn_type = classify_row(amt, name, source)
            f_kinds[txn_type] += 1

            # Write to Raw (always — Raw is the immutable landing log).
            raw_ws.cell(row=raw_row, column=1, value=tid)
            raw_ws.cell(row=raw_row, column=2, value=d.to_pydatetime()).number_format = DATE_FMT
            raw_ws.cell(row=raw_row, column=3, value=name)
            raw_ws.cell(row=raw_row, column=4, value=name)
            raw_ws.cell(row=raw_row, column=5, value=amt).number_format = MONEY_FMT
            raw_ws.cell(row=raw_row, column=6, value=acct)
            raw_ws.cell(row=raw_row, column=7, value=csv.name)
            raw_ws.cell(row=raw_row, column=8, value=now.strftime("%Y-%m-%d %H:%M:%S"))
            raw_ws.cell(row=raw_row, column=9, value=txn_type)
            # For inflows, classify income type/source so the month tab can pull actuals.
            if txn_type == "inflow":
                inc_type, inc_source = classify_income(name, income_rules)
                if inc_type:
                    raw_ws.cell(row=raw_row, column=10, value=inc_type)
                    raw_ws.cell(row=raw_row, column=11, value=inc_source)
            raw_row += 1
            f_raw += 1

            # Post to Ledger for purchases (positive) and refunds (negative offset).
            if txn_type in ("purchase", "refund") and tid not in ledger_ids:
                main, sub, loc, _ = categorize(name, rules)
                signed = round(abs(amt), 2) if txn_type == "purchase" else -round(abs(amt), 2)
                led_ws.cell(row=led_row, column=1, value=d.to_pydatetime()).number_format = DATE_FMT
                led_ws.cell(row=led_row, column=2, value=main)
                led_ws.cell(row=led_row, column=3, value=sub)
                led_ws.cell(row=led_row, column=4, value=loc)
                led_ws.cell(row=led_row, column=5, value=signed).number_format = MONEY_FMT
                led_ws.cell(row=led_row, column=6, value=d.month)
                led_ws.cell(row=led_row, column=7, value=tid)
                led_row += 1
                ledger_ids.add(tid)
                f_led += 1

        per_file.append((csv.name, source["name"], f_raw, f_led, f_dup, f_kinds))
        totals["raw"] += f_raw
        totals["led"] += f_led
        totals["dup"] += f_dup
        for k, v in f_kinds.items():
            totals[k] += v

        # Archive only files we successfully ingested.
        ts = now.strftime("%Y%m%d-%H%M%S")
        shutil.move(str(csv), str(ARCHIVE / f"{ts}__{csv.name}"))

    wb.save(WORKBOOK)

    print("\n=== Ingestion Summary ===")
    for entry in per_file:
        name, src, fr, fl, fd, kinds = entry
        if src == "unrecognized":
            print(f"  {name}: NOT INGESTED (no matching source — see warnings above)")
            continue
        print(f"  {name}  →  {src}")
        print(f"      {fr} new raw, {fl} posted to Ledger, {fd} duplicate(s)")
        print(f"      breakdown: purchases={kinds['purchase']}, refunds={kinds['refund']}, "
              f"transfers={kinds['transfer']}, inflows={kinds['inflow']}")
    print(f"  -------------------------------------------")
    print(f"  Totals — Raw: {totals['raw']} | Ledger: {totals['led']} | Dupes: {totals['dup']}")
    print(f"  Purchases: {totals['purchase']}  Refunds: {totals['refund']}  "
          f"Transfers (not posted): {totals['transfer']}  Inflows (not posted): {totals['inflow']}")


def recategorize():
    """Re-apply CategoryRules to existing Ledger rows.
    Only updates rows where a rule actually matches — manual one-off categorizations
    (e.g. CHECK → Housing/New Home) are preserved untouched."""
    rules = load_rules(WORKBOOK)
    wb = load_workbook(WORKBOOK)
    led = wb["Ledger"]
    changed = preserved = 0
    for r in range(2, led.max_row + 1):
        loc_name = led.cell(row=r, column=4).value
        src = led.cell(row=r, column=7).value
        name = None
        if src and isinstance(src, str) and "|" in src:
            name = src.split("|", 3)[-1]
        name = name or loc_name
        if not name:
            continue
        main, sub, loc, matched = categorize(str(name), rules)
        if not matched:
            # No rule fired — leave whatever Main/Sub/Location is there alone (preserves one-offs).
            preserved += 1
            continue
        if (led.cell(row=r, column=2).value, led.cell(row=r, column=3).value) != (main, sub):
            led.cell(row=r, column=2, value=main)
            led.cell(row=r, column=3, value=sub)
            led.cell(row=r, column=4, value=loc)
            changed += 1
    wb.save(WORKBOOK)
    print(f"Recategorized {changed} Ledger row(s); preserved {preserved} unmatched row(s).")


# ---------- Monthly dashboard (zero-based budgeting) ----------
DASH_TOTAL_FILL = PatternFill("solid", start_color="1F3864")
DASH_TOTAL_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=11)
DASH_MAIN_FILL = PatternFill("solid", start_color="D9E1F2")
DASH_WARN_FILL = PatternFill("solid", start_color="FFF2CC")  # yellow (over 80%)
DASH_OVER_FILL = PatternFill("solid", start_color="FCE4D6")  # red (over 100%)
# Subtotal-row currency format: $ next to number, no decimals, parens for negatives, dash for zero.
SUBTOTAL_MONEY_FMT = '"$"#,##0;("$"#,##0);"-"'
# Sub-row format: same shape, no $ (less visual clutter at the sub level).
SUB_MONEY_FMT = '#,##0;(#,##0);"-"'


def _month_tab_name(year: int, month: int) -> str:
    """Sortable, predictable: '2026-04 Apr'."""
    return f"{year}-{month:02d} {calendar.month_abbr[month]}"


def _parse_bool_cell(val):
    """Robustly parse a Rollover cell. Excel stores user-typed TRUE/FALSE as the formula
    strings '=TRUE()' / '=FALSE()' which a naïve bool() would treat as truthy."""
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(val)
    if isinstance(val, str):
        s = val.strip().upper().replace("=", "").replace("(", "").replace(")", "").replace(" ", "")
        return s in ("TRUE", "1", "YES", "Y", "T")
    return False


def _outline_box(ws, top_row, bottom_row, left_col, right_col, side):
    """Apply a thick border around the perimeter of a cell range without disturbing
    existing fonts/fills. Inner borders are left as-is."""
    for r in range(top_row, bottom_row + 1):
        for c in range(left_col, right_col + 1):
            cell = ws.cell(row=r, column=c)
            existing = cell.border
            cell.border = Border(
                top=side if r == top_row else existing.top,
                bottom=side if r == bottom_row else existing.bottom,
                left=side if c == left_col else existing.left,
                right=side if c == right_col else existing.right,
            )


def _load_rollover_flags(wb):
    """Read the Rollover column from the Categories sheet. Returns {(Main, Sub): bool}."""
    flags = {}
    if "Categories" not in wb.sheetnames:
        return flags
    for row in wb["Categories"].iter_rows(min_row=2, values_only=True):
        if row and row[0] and row[1]:
            flags[(row[0], row[1])] = _parse_bool_cell(row[2]) if len(row) >= 3 else False
    return flags


def build_month_tab(wb, year: int, month: int, preserve_planned: bool = True):
    """Create or rebuild a budget tab for a single month.

    Layout (top to bottom):
      Row 1: Title
      Rows 2-5: SUMMARY PANEL — planned/actual Income vs Spending, plus Net
      Row 7: INCOME section header
      Row 8: column headers (Type, Source, Planned, -, -, Actual, Remaining, % Recv)
      Rows 9+: income rows (one per Type+Source in INCOME_TAXONOMY)
      Row Xi: Income subtotal
      Row Xi+2: SPENDING section header
      Row Xi+3: column headers (Main, Sub, Planned, Rolled Over, Available, Actual, Remaining, % Used)
      Rows Xi+4+: spending rows with per-Main subtotals

    Spending rows columns:
      Planned       : user-editable monthly budget
      Rolled Over   : for rollover-flagged categories only — accumulates surplus from prior months
      Available     : Planned + Rolled Over
      Actual        : SUMIFS from Ledger filtered by date range
      Remaining     : Available - Actual
      % Used        : Actual / Available  (yellow at 80-100%, red over 100%)

    Income rows columns are aligned to the same 8 columns for visual consistency
    (Rolled Over and Available are blank/0 for income).

    Round-trip safe: rebuilding preserves user-entered Planned values on both income and
    spending sides — so adding a new Sub/income source doesn't wipe edits."""
    sheet_name = _month_tab_name(year, month)
    month_full = calendar.month_name[month]
    rollover_flags = _load_rollover_flags(wb)

    # Capture existing Planned values (round-trip preservation), keyed by (label1, label2)
    planned_saved = {}
    if sheet_name in wb.sheetnames:
        if preserve_planned:
            old = wb[sheet_name]
            for r in old.iter_rows(values_only=True):
                if r and len(r) >= 3 and r[0] and r[1] and r[1] != "(all)" and r[1] != "(Total)":
                    val = r[2]
                    if isinstance(val, (int, float)) and val > 0:
                        planned_saved[(r[0], r[1])] = val
        wb.remove(wb[sheet_name])

    ws = wb.create_sheet(sheet_name)
    ws.sheet_view.showGridLines = False  # cleaner dashboard look
    nxt_year = year + (1 if month == 12 else 0)
    nxt_month = 1 if month == 12 else month + 1
    d_start = f"DATE({year},{month},1)"
    d_end = f"DATE({nxt_year},{nxt_month},1)"
    d_year_start = f"DATE({year},1,1)"  # for rollover formula
    title_font = Font(name=FONT_NAME, bold=True, size=14)
    summary_font = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=11)

    # === Row 1: Title ===
    ws.cell(row=1, column=1, value=f"{month_full} {year} Budget").font = title_font
    ws.merge_cells("A1:H1")

    # === Rows 2-5: Summary panel ===
    ws.cell(row=2, column=2, value="PLANNED")
    ws.cell(row=2, column=3, value="ACTUAL")
    ws.cell(row=3, column=1, value="Total Income")
    ws.cell(row=4, column=1, value="Total Spending")
    ws.cell(row=5, column=1, value="Net (Income − Spending)")
    for r in range(2, 6):
        for c in range(1, 4):
            ws.cell(row=r, column=c).fill = DASH_TOTAL_FILL
            ws.cell(row=r, column=c).font = summary_font

    # === Row 7: INCOME section header ===
    income_hdr_row = 7
    for c in range(1, 9):
        ws.cell(row=income_hdr_row, column=c).fill = HEADER_FILL
        ws.cell(row=income_hdr_row, column=c).font = HEADER_FONT
        ws.cell(row=income_hdr_row, column=c).alignment = Alignment(horizontal="center")
        ws.cell(row=income_hdr_row, column=c).border = BORDER
    for c, h in enumerate(["Income Type", "Source", "Planned", "", "", "Actual", "Remaining", "% Recv"], 1):
        ws.cell(row=income_hdr_row, column=c, value=h)

    # === Income rows ===
    row = income_hdr_row + 1
    income_first_data_row = row
    income_sub_rows = []
    band_counter = 0  # for alternating banding
    for inc_type, sources in INCOME_TAXONOMY.items():
        type_row = row
        for c in range(1, 9):
            ws.cell(row=type_row, column=c).fill = DASH_MAIN_FILL
            ws.cell(row=type_row, column=c).font = BODY_BOLD
        ws.cell(row=type_row, column=1, value=inc_type)
        ws.cell(row=type_row, column=2, value="(all)")
        first_src_row = row + 1
        for src in sources:
            row += 1
            ws.cell(row=row, column=1, value=inc_type)
            ws.cell(row=row, column=2, value=src)
            ws.cell(row=row, column=3, value=planned_saved.get((inc_type, src), 0))
            # Actual income: SUMIFS over Raw inflows for this month
            ws.cell(row=row, column=6, value=(
                f'=SUMIFS(Transactions_Raw!E:E,'
                f'Transactions_Raw!J:J,"{inc_type}",Transactions_Raw!K:K,"{src}",'
                f'Transactions_Raw!B:B,">="&{d_start},Transactions_Raw!B:B,"<"&{d_end})'
            ))
            ws.cell(row=row, column=7, value=f"=C{row}-F{row}")
            ws.cell(row=row, column=8, value=f"=IFERROR(F{row}/C{row},0)")
            for c in (3, 6, 7): ws.cell(row=row, column=c).number_format = SUB_MONEY_FMT
            ws.cell(row=row, column=8).number_format = "0%"
            for c in range(1, 9):
                ws.cell(row=row, column=c).font = BODY_FONT
                if band_counter % 2 == 1:
                    ws.cell(row=row, column=c).fill = BAND_FILL
            band_counter += 1
            income_sub_rows.append(row)
        last_src_row = row
        ws.cell(row=type_row, column=3, value=f"=SUM(C{first_src_row}:C{last_src_row})").number_format = SUBTOTAL_MONEY_FMT
        ws.cell(row=type_row, column=6, value=f"=SUM(F{first_src_row}:F{last_src_row})").number_format = SUBTOTAL_MONEY_FMT
        ws.cell(row=type_row, column=7, value=f"=C{type_row}-F{type_row}").number_format = SUBTOTAL_MONEY_FMT
        ws.cell(row=type_row, column=8, value=f"=IFERROR(F{type_row}/C{type_row},0)")
        ws.cell(row=type_row, column=8).number_format = "0%"
        row += 1
    income_last_row = row - 1

    # === Total Income row (right below income section) ===
    total_income_row = row
    for c in range(1, 9):
        ws.cell(row=total_income_row, column=c).fill = DASH_TOTAL_FILL
        ws.cell(row=total_income_row, column=c).font = DASH_TOTAL_FONT
    ws.cell(row=total_income_row, column=1, value="TOTAL INCOME")
    ws.cell(row=total_income_row, column=2, value="(Total)")
    planned_inc_refs = ",".join(f"C{r}" for r in income_sub_rows)
    actual_inc_refs = ",".join(f"F{r}" for r in income_sub_rows)
    ws.cell(row=total_income_row, column=3, value=f"=SUM({planned_inc_refs})").number_format = MONEY_FMT
    ws.cell(row=total_income_row, column=6, value=f"=SUM({actual_inc_refs})").number_format = MONEY_FMT
    ws.cell(row=total_income_row, column=7, value=f"=C{total_income_row}-F{total_income_row}").number_format = MONEY_FMT
    ws.cell(row=total_income_row, column=8, value=f"=IFERROR(F{total_income_row}/C{total_income_row},0)")
    ws.cell(row=total_income_row, column=8).number_format = "0%"
    row += 2

    # === Spending section header ===
    spend_hdr_row = row
    for c in range(1, 9):
        ws.cell(row=spend_hdr_row, column=c).fill = HEADER_FILL
        ws.cell(row=spend_hdr_row, column=c).font = HEADER_FONT
        ws.cell(row=spend_hdr_row, column=c).alignment = Alignment(horizontal="center")
        ws.cell(row=spend_hdr_row, column=c).border = BORDER
    for c, h in enumerate(["Main Category", "Sub Category", "Planned", "Rolled Over",
                            "Available", "Actual", "Remaining", "% Used"], 1):
        ws.cell(row=spend_hdr_row, column=c, value=h)
    row += 1

    # === Spending rows ===
    spending_first_data_row = row
    spending_sub_rows = []
    band_counter = 0
    for main, subs in TAXONOMY.items():
        main_row = row
        for c in range(1, 9):
            ws.cell(row=main_row, column=c).fill = DASH_MAIN_FILL
            ws.cell(row=main_row, column=c).font = BODY_BOLD
        ws.cell(row=main_row, column=1, value=main)
        ws.cell(row=main_row, column=2, value="(all)")
        first_sub_row = row + 1
        for sub in subs:
            row += 1
            is_rollover = rollover_flags.get((main, sub), False)
            ws.cell(row=row, column=1, value=main)
            ws.cell(row=row, column=2, value=sub)
            ws.cell(row=row, column=3, value=planned_saved.get((main, sub), 0))
            # Rolled Over: 0 unless flagged; if flagged, accumulated surplus from prior months of this year.
            if is_rollover and month > 1:
                ws.cell(row=row, column=4, value=(
                    f'={month - 1}*C{row}'
                    f'-SUMIFS(Ledger!E:E,Ledger!B:B,"{main}",Ledger!C:C,"{sub}",'
                    f'Ledger!A:A,">="&{d_year_start},Ledger!A:A,"<"&{d_start})'
                ))
            else:
                ws.cell(row=row, column=4, value=0)
            ws.cell(row=row, column=5, value=f"=C{row}+D{row}")  # Available
            ws.cell(row=row, column=6, value=(  # Actual
                f'=SUMIFS(Ledger!E:E,Ledger!B:B,"{main}",Ledger!C:C,"{sub}",'
                f'Ledger!A:A,">="&{d_start},Ledger!A:A,"<"&{d_end})'
            ))
            ws.cell(row=row, column=7, value=f"=E{row}-F{row}")     # Remaining (off Available)
            ws.cell(row=row, column=8, value=f"=IFERROR(F{row}/E{row},0)")  # % Used
            for c in (3, 4, 5, 6, 7): ws.cell(row=row, column=c).number_format = SUB_MONEY_FMT
            ws.cell(row=row, column=8).number_format = "0%"
            for c in range(1, 9):
                ws.cell(row=row, column=c).font = BODY_FONT
                if band_counter % 2 == 1:
                    ws.cell(row=row, column=c).fill = BAND_FILL
            # Sub rows get outline level 1 so the Main section collapses cleanly.
            ws.row_dimensions[row].outline_level = 1
            band_counter += 1
            spending_sub_rows.append(row)
        last_sub_row = row
        # Main subtotal formulas (subtotal-row currency format)
        ws.cell(row=main_row, column=3, value=f"=SUM(C{first_sub_row}:C{last_sub_row})").number_format = SUBTOTAL_MONEY_FMT
        ws.cell(row=main_row, column=4, value=f"=SUM(D{first_sub_row}:D{last_sub_row})").number_format = SUBTOTAL_MONEY_FMT
        ws.cell(row=main_row, column=5, value=f"=SUM(E{first_sub_row}:E{last_sub_row})").number_format = SUBTOTAL_MONEY_FMT
        ws.cell(row=main_row, column=6, value=f"=SUM(F{first_sub_row}:F{last_sub_row})").number_format = SUBTOTAL_MONEY_FMT
        ws.cell(row=main_row, column=7, value=f"=E{main_row}-F{main_row}").number_format = SUBTOTAL_MONEY_FMT
        ws.cell(row=main_row, column=8, value=f"=IFERROR(F{main_row}/E{main_row},0)")
        ws.cell(row=main_row, column=8).number_format = "0%"
        # Thick border around this Main section (Main row + its subs) for visual scanning.
        _outline_box(ws, main_row, last_sub_row, 1, 8, SECTION_SIDE)
        row += 2
    spending_last_row = row - 2
    # Match J.R.'s grouping convention (summary +/- button below the group, his Excel default).
    ws.sheet_properties.outlinePr.summaryBelow = True

    # === Total Spending row (just below spending section) ===
    total_spend_row = row
    for c in range(1, 9):
        ws.cell(row=total_spend_row, column=c).fill = DASH_TOTAL_FILL
        ws.cell(row=total_spend_row, column=c).font = DASH_TOTAL_FONT
    ws.cell(row=total_spend_row, column=1, value="TOTAL SPENDING")
    ws.cell(row=total_spend_row, column=2, value="(Total)")
    planned_sp_refs = ",".join(f"C{r}" for r in spending_sub_rows)
    rolled_sp_refs = ",".join(f"D{r}" for r in spending_sub_rows)
    avail_sp_refs = ",".join(f"E{r}" for r in spending_sub_rows)
    actual_sp_refs = ",".join(f"F{r}" for r in spending_sub_rows)
    ws.cell(row=total_spend_row, column=3, value=f"=SUM({planned_sp_refs})").number_format = MONEY_FMT
    ws.cell(row=total_spend_row, column=4, value=f"=SUM({rolled_sp_refs})").number_format = MONEY_FMT
    ws.cell(row=total_spend_row, column=5, value=f"=SUM({avail_sp_refs})").number_format = MONEY_FMT
    ws.cell(row=total_spend_row, column=6, value=f"=SUM({actual_sp_refs})").number_format = MONEY_FMT
    ws.cell(row=total_spend_row, column=7, value=f"=E{total_spend_row}-F{total_spend_row}").number_format = MONEY_FMT
    ws.cell(row=total_spend_row, column=8, value=f"=IFERROR(F{total_spend_row}/E{total_spend_row},0)")
    ws.cell(row=total_spend_row, column=8).number_format = "0%"

    # === Backfill summary panel (rows 2-5) ===
    # Income row 3 references total_income_row C and F
    ws.cell(row=3, column=2, value=f"=C{total_income_row}").number_format = SUBTOTAL_MONEY_FMT
    ws.cell(row=3, column=3, value=f"=F{total_income_row}").number_format = SUBTOTAL_MONEY_FMT
    # Spending row 4 references total_spend_row C (planned base) and F (actual)
    ws.cell(row=4, column=2, value=f"=C{total_spend_row}").number_format = SUBTOTAL_MONEY_FMT
    ws.cell(row=4, column=3, value=f"=F{total_spend_row}").number_format = SUBTOTAL_MONEY_FMT
    # Net row 5: Income - Spending (planned and actual)
    ws.cell(row=5, column=2, value=f"=B3-B4").number_format = SUBTOTAL_MONEY_FMT
    ws.cell(row=5, column=3, value=f"=C3-C4").number_format = SUBTOTAL_MONEY_FMT
    # D5: dynamic alert message — surplus, deficit, or balanced
    ws.cell(row=5, column=4, value=(
        '=IF(B5>0, "← Not every dollar has been given a job", '
        'IF(B5<0, "← Planned Expenses higher than earnings", '
        '"✓ Every dollar has a job"))'
    ))
    ws.cell(row=5, column=4).fill = DASH_TOTAL_FILL
    ws.cell(row=5, column=4).font = summary_font
    ws.cell(row=5, column=4).alignment = Alignment(horizontal="left")
    for r in range(3, 6):
        for c in (2, 3):
            ws.cell(row=r, column=c).fill = DASH_TOTAL_FILL
            ws.cell(row=r, column=c).font = summary_font

    # Column widths + freeze
    for col, w in {"A": 18, "B": 26, "C": 11, "D": 12, "E": 12, "F": 11, "G": 12, "H": 9}.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A8"

    # % Used gradient on col H (spending sub rows).
    # 100% sits at yellow (hitting plan is fine). The ramp to deep red is steep — by 150% the
    # cell is solid deep red, so 117% reads as orange, 133% as red-orange, 150%+ all clamp to
    # deep red. Extreme outliers (300%, 425%) all look the same deep red, but that IS the
    # outlier signal: "find the solid-red cells; those are the ones to address first."
    pct_range = f"H{spending_first_data_row}:H{spending_last_row}"
    ws.conditional_formatting.add(
        pct_range,
        ColorScaleRule(
            start_type="num", start_value=0,   start_color="FF63BE7B",  # green
            mid_type="num",   mid_value=1.0,   mid_color="FFFFEB84",    # yellow at 100%
            end_type="num",   end_value=1.5,   end_color="FFC00000",    # deep red at 150%+
        ),
    )


def build_all_month_tabs(preserve_planned: bool = True):
    """Build/refresh a tab for every (year, month) present in the Ledger."""
    wb = load_workbook(WORKBOOK)
    led = wb["Ledger"]
    months = set()
    for r in led.iter_rows(min_row=2, values_only=True):
        if r and r[0]:
            d = r[0]
            try:
                months.add((d.year, d.month))
            except AttributeError:
                continue
    if not months:
        print("Ledger is empty — no months to build.")
        return
    for y, m in sorted(months):
        build_month_tab(wb, y, m, preserve_planned=preserve_planned)
        print(f"  Built {_month_tab_name(y, m)}")
    # Move all month tabs to the front (after Ledger) for visibility
    desired_front = sorted([s for s in wb.sheetnames if len(s) >= 7 and s[:4].isdigit() and s[4] == "-"])
    for i, name in enumerate(desired_front):
        wb.move_sheet(wb[name], offset=-(wb.index(wb[name]) - i))
    wb.save(WORKBOOK)
    print(f"Saved {len(months)} month tab(s) to {WORKBOOK.name}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--init", action="store_true")
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--recategorize", action="store_true")
    ap.add_argument("--month", help="Build/refresh budget tab for YYYY-MM (preserves Planned values).")
    ap.add_argument("--all-months", action="store_true",
                    help="Build/refresh budget tabs for every month present in the Ledger.")
    args = ap.parse_args()

    INBOX.mkdir(exist_ok=True)
    ARCHIVE.mkdir(exist_ok=True)

    if args.init:
        if WORKBOOK.exists() and not args.force:
            print(f"{WORKBOOK} exists. Use --force to overwrite.")
            return
        if WORKBOOK.exists():
            guard_before_write()  # --force overwrite of an existing workbook — still back it up
        build_workbook(WORKBOOK)
        print(f"Created {WORKBOOK}")
        return

    if not WORKBOOK.exists():
        build_workbook(WORKBOOK)
        print(f"Created {WORKBOOK}")
    else:
        guard_before_write()  # every path below writes to the existing workbook

    if args.recategorize:
        recategorize()
        return

    if args.all_months:
        build_all_month_tabs()
        return

    if args.month:
        try:
            y, m = [int(x) for x in args.month.split("-")]
        except Exception:
            print(f"--month expects YYYY-MM (e.g. 2026-04); got '{args.month}'")
            return
        wb = load_workbook(WORKBOOK)
        build_month_tab(wb, y, m)
        # Move new tab to front
        wb.move_sheet(wb[_month_tab_name(y, m)],
                      offset=-(wb.index(wb[_month_tab_name(y, m)])))
        wb.save(WORKBOOK)
        print(f"Built {_month_tab_name(y, m)}")
        return

    ingest()


if __name__ == "__main__":
    main()
