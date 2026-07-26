#!/usr/bin/env python3
"""
Shared configuration for the two-phase bank export automation.

Phase 1 (open_sites.py) launches Chrome and waits for J.R. to log in by hand.
Phase 2 (pull_and_ingest.py) attaches to that same Chrome and drives the exports.

The two phases are separate processes, so the browser CANNOT be owned by Playwright
(Playwright kills the browser when its process exits). Instead phase 1 spawns Chrome
detached with a remote-debugging port, and phase 2 attaches over CDP.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import time
from datetime import date
from pathlib import Path

REPO_DIR = Path(__file__).resolve().parent

# Mirrors ledger_engine.py's DATA_DIR resolution so both agree on where Inbox lives.
DATA_DIR = Path(os.environ.get(
    "BUDGET_DATA_DIR",
    "/Users/jamesgibson/Documents/Claude/Projects/Budget",
))
INBOX = DATA_DIR / "Inbox"
DOWNLOADS = Path(os.environ.get("BUDGET_DOWNLOADS_DIR", Path.home() / "Downloads"))

# Chrome profile holding bank session cookies. Deliberately OUTSIDE the repo -- this
# directory can authenticate as J.R. into live bank accounts and must never be committed.
# ~/Library/Application Support is the macOS-correct home for this and is not inside any repo.
PROFILE_DIR = Path(os.environ.get(
    "BUDGET_BROWSER_PROFILE",
    Path.home() / "Library" / "Application Support" / "BudgetAutomation" / "chrome-profile",
))

CDP_PORT = int(os.environ.get("BUDGET_CDP_PORT", "9222"))
CDP_URL = f"http://127.0.0.1:{CDP_PORT}"

CHROME_APP = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"


def stamp() -> str:
    """Date suffix for renamed exports."""
    return date.today().isoformat()


# ---------------------------------------------------------------------------
# Site registry
#
# url_match  -> substring used to find the right already-open tab in phase 2
# enabled    -> False sites are skipped entirely (kept here so the reason is recorded)
# ---------------------------------------------------------------------------
SITES = {
    "wells_fargo": {
        "label": "Wells Fargo (Checking + Active Cash Visa)",
        "url": "https://www.wellsfargo.com/",
        "url_match": "wellsfargo.com",
        "enabled": True,
        "login_hint": "Click Sign On and complete login (including any 2FA).",
        # Two exports come off ONE download page by switching the account dropdown.
        # Wells Fargo names every download generically regardless of account picked,
        # so the rename below is a CORRECTNESS requirement, not cosmetics:
        # verified against ledger_engine.detect_source(), the raw "CreditCard.csv"
        # misdetects as "Wells Fargo Checking" because both WF sources declare an
        # identical header_signature and only filename hints break the tie.
        "exports": [
            {"account": "Checking",    "rename_to": "Wells Fargo Checking {stamp}.csv"},
            {"account": "Active Cash", "rename_to": "Wells Fargo Credit Card {stamp}.csv"},
        ],
    },
    "costco_citi": {
        "label": "Costco Citi",
        "url": "https://www.citicards.com/",
        "url_match": "citi.com",
        "enabled": True,
        "login_hint": "Log in at citicards.com; you should land on online.citi.com.",
        # Raw download is "Year to date.CSV" -- already unique, but renamed for consistency
        # and to add filename hints ("costco"/"citi") on top of the header match.
        "exports": [
            {"account": "Year to date", "rename_to": "Costco Citi {stamp}.csv"},
        ],
    },
    "goldman_sachs": {
        "label": "Goldman Sachs - GS Select Savings",
        "url": "https://www.gsselect.com/",
        "url_match": "gsselect.com",
        "enabled": True,
        "login_hint": "Log in to GS Select (this is NOT Marcus -- different portal).",
        # PDF only; no CSV export exists for this product. ledger_engine.py ignores
        # non-CSV files in Inbox harmlessly, and parse_gs_statement.py reads the PDF.
        "exports": [
            {"account": "Latest statement", "rename_to": "Goldman Sachs Statement {stamp}.pdf"},
        ],
    },
    "discover": {
        "label": "Discover",
        "url": "https://www.discover.com/",
        "url_match": "discover.com",
        "enabled": False,
        # Mapped 2026-07-25: mid-migration into Capital One, "access to features limited"
        # banner, URL on a /migration path, no export control anywhere in Recent/All Activity.
        # Discover says full features return 2026-07-27. Re-map the UI before re-enabling --
        # the post-migration flow and CSV format may both differ from what was seen today.
        "disabled_reason": "Blocked: mid-migration to Capital One, no export available. Recheck after 2026-07-27.",
        "exports": [],
    },
}


def enabled_sites() -> dict:
    return {k: v for k, v in SITES.items() if v.get("enabled")}


# ---------------------------------------------------------------------------
# Chrome process management
# ---------------------------------------------------------------------------
def chrome_binary() -> Path:
    p = Path(CHROME_APP)
    if not p.exists():
        raise SystemExit(
            f"Google Chrome not found at {CHROME_APP}\n"
            "Install Chrome, or point CHROME_APP in bank_sites.py at your browser."
        )
    return p


def chrome_is_running() -> bool:
    """True if something is already listening on the CDP port."""
    import socket
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.5)
        return s.connect_ex(("127.0.0.1", CDP_PORT)) == 0


def open_tabs_via_cdp(urls: list[str]) -> None:
    """Open tabs in an ALREADY-RUNNING Chrome using the HTTP debug endpoint.

    Needed because closing every Chrome window leaves the process alive with zero
    browser contexts, and in that state Playwright's connect_over_cdp() fails outright
    with "Browser context management is not supported". Creating a target this way
    gives Chrome a window again, so phase 2 can attach.
    Skips any site that already has a tab open, so re-running never piles up duplicates.
    """
    import json
    import urllib.parse
    import urllib.request

    try:
        with urllib.request.urlopen(f"{CDP_URL}/json/list", timeout=10) as r:
            open_urls = [t.get("url", "") for t in json.load(r)]
    except Exception:
        open_urls = []

    for url in urls:
        host = urllib.parse.urlparse(url).netloc.replace("www.", "")
        if any(host in u for u in open_urls):
            continue
        req = urllib.request.Request(
            f"{CDP_URL}/json/new?{urllib.parse.quote(url, safe='')}", method="PUT"
        )
        try:
            urllib.request.urlopen(req, timeout=15).read()
        except Exception as e:
            raise SystemExit(f"Could not open {url} in the running Chrome: {e}")


def launch_chrome(urls: list[str]) -> None:
    """Spawn Chrome DETACHED so it outlives this process and phase 2 can attach."""
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    args = [
        str(chrome_binary()),
        f"--remote-debugging-port={CDP_PORT}",
        f"--user-data-dir={PROFILE_DIR}",
        "--no-first-run",
        "--no-default-browser-check",
        *urls,
    ]
    subprocess.Popen(
        args,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        start_new_session=True,   # detach: survives this script exiting
    )
    for _ in range(40):           # wait up to ~20s for the debug port
        if chrome_is_running():
            return
        time.sleep(0.5)
    raise SystemExit("Chrome launched but the debugging port never opened.")


# ---------------------------------------------------------------------------
# Download capture
# ---------------------------------------------------------------------------
TCC_HELP = (
    "macOS is blocking access. Grant your terminal access to the folder in\n"
    "System Settings > Privacy & Security > Files and Folders, then re-run."
)


def snapshot_downloads() -> set[Path]:
    """Best-effort listing of ~/Downloads, used only to spot new files for the FALLBACK
    capture path. Playwright's expect_download() needs none of this, so a permission
    problem here must not abort a run that would otherwise succeed -- degrade to an
    empty snapshot and let wait_for_new_download() raise if it is genuinely needed."""
    try:
        return {p for p in DOWNLOADS.iterdir() if p.is_file()}
    except (PermissionError, OSError):
        return set()


def wait_for_new_download(before: set[Path], timeout: int = 120) -> Path:
    """Fallback for downloads Playwright can't see (e.g. Chrome's PDF viewer save button,
    which can route through a native OS dialog outside the page context)."""
    try:
        DOWNLOADS.iterdir().__next__()
    except (PermissionError, OSError) as e:
        raise SystemExit(f"Cannot read {DOWNLOADS} ({e.__class__.__name__})\n{TCC_HELP}")
    except StopIteration:
        pass

    deadline = time.time() + timeout
    while time.time() < deadline:
        now = {p for p in DOWNLOADS.iterdir() if p.is_file()}
        new = [p for p in now - before if not p.name.endswith((".crdownload", ".part"))]
        if new:
            newest = max(new, key=lambda p: p.stat().st_mtime)
            size = -1
            while size != newest.stat().st_size:   # wait for the write to settle
                size = newest.stat().st_size
                time.sleep(0.5)
            return newest
        time.sleep(0.5)
    raise TimeoutError(f"No new file appeared in {DOWNLOADS} within {timeout}s.")


def save_bytes_to_inbox(data: bytes, new_name: str) -> Path:
    """Write already-fetched bytes straight into Inbox/.

    Used when a site exposes a direct download URL that can be fetched through the
    browser's authenticated session (GS Select). This skips the Downloads folder,
    Chrome's PDF viewer and any native save dialog entirely -- all of which are
    fragile or invisible to Playwright.
    """
    INBOX.mkdir(parents=True, exist_ok=True)
    dest = _free_path(INBOX / new_name)
    dest.write_bytes(data)
    return dest


def _free_path(dest: Path) -> Path:
    """First non-colliding path, treating "cannot tell" as taken (see move_to_inbox)."""
    def taken(p: Path) -> bool:
        try:
            return p.exists() or p.is_symlink()
        except PermissionError:
            try:
                p.stat()
                return True
            except FileNotFoundError:
                return False
            except PermissionError:
                return True

    n, out = 2, dest
    while taken(out):
        out = dest.with_name(f"{dest.stem} ({n}){dest.suffix}")
        n += 1
    return out


def move_to_inbox(src: Path, new_name: str) -> Path:
    """Rename per the source's rule and move into Inbox/ for ledger_engine.py."""
    # Path.exists() swallows PermissionError and returns False, which would make the
    # de-dup check silently no-op and let shutil.move() overwrite a real file, so
    # _free_path() treats "cannot tell" as "taken".
    INBOX.mkdir(parents=True, exist_ok=True)
    dest = _free_path(INBOX / new_name)
    shutil.move(str(src), str(dest))
    return dest
