#!/usr/bin/env python3
"""
Phase 2: attach to the Chrome opened by open_sites.py, drive each site's export flow,
rename + file the downloads into Inbox/, then run ledger_engine.py.

This script NEVER types credentials and never touches MFA. It asks you to confirm
login per site before it touches that tab.

Usage:
    .venv/bin/python pull_and_ingest.py              # all enabled sites
    .venv/bin/python pull_and_ingest.py wells_fargo  # one site
    .venv/bin/python pull_and_ingest.py --no-ingest  # export only, skip ledger_engine

SELECTOR STATUS
  wells_fargo   VERIFIED 2026-07-25 -- ran end to end, both CSVs filed and detected.
  goldman_sachs VERIFIED 2026-07-26 -- ran end to end, PDF filed and parsed.
  costco_citi   PARTIAL 2026-07-26 -- navigation mapped; period dropdown and export
                dialog still unverified (see export_costco_citi).
Every step fails LOUDLY with the step name rather than silently continuing.
"""

from __future__ import annotations

import argparse
import re
import subprocess
import sys
from pathlib import Path
from urllib.parse import urljoin

import bank_sites as bs

try:
    from playwright.sync_api import TimeoutError as PWTimeout
    from playwright.sync_api import sync_playwright
except ImportError:
    raise SystemExit("Playwright missing. Run: .venv/bin/python -m pip install playwright")

STEP_TIMEOUT = 45_000  # ms; banks are slow, but a wrong selector should not hang forever


def step(name: str):
    """Announce a step so a failure message names exactly which selector broke."""
    print(f"    - {name}")


def find_tab(browser, url_match: str):
    """Locate the already-open, already-logged-in tab for a site."""
    for context in browser.contexts:
        for page in context.pages:
            if url_match in page.url:
                return page
    raise RuntimeError(
        f"No open tab matching '{url_match}'. Did you run open_sites.py and log in?"
    )


LOGGED_OUT_MARKERS = re.compile(
    r"secure login|sign on to view|enter your (username|user id|email)|"
    r"password\s*$|session (has )?(expired|timed out)", re.I | re.M
)


def assert_session_alive(page, label: str) -> None:
    """Fail loudly when a tab has silently fallen back to a login screen.

    Observed on GS Select 2026-07-26: an expired session does NOT error. The SPA
    renders skeleton placeholders forever, logs nothing to the console, and never
    fires its statement API call -- so a naive script would just time out on a
    selector and blame the selector. Checking for login text turns that into a
    clear "log in again" message.
    """
    try:
        text = page.inner_text("body", timeout=10_000)
    except Exception:
        return  # can't read the page; let the normal step failure report it
    if LOGGED_OUT_MARKERS.search(text[:4000]):
        raise RuntimeError(
            f"{label}: this tab is showing a login screen -- the session expired. "
            "Log in again in the browser, then re-run."
        )


def confirm_logged_in(site: dict) -> bool:
    """Hard requirement: never automate a tab until J.R. confirms login finished."""
    ans = input(f"  Are you fully logged into {site['label']}? [y/N/skip] ").strip().lower()
    return ans in ("y", "yes")


# ---------------------------------------------------------------------------
# Per-site export flows
# ---------------------------------------------------------------------------
def export_wells_fargo(page, site) -> list[Path]:
    """Both accounts export from ONE download page by switching the account dropdown.
    WF names every file generically (Checking.csv / CreditCard.csv) regardless of the
    account chosen, so each file is renamed IMMEDIATELY after its own download --
    never batch the renames, or the two become impossible to tell apart.

    Selectors verified against the live site 2026-07-25:
      - "Download Account Activity" is a <button>, not a link.
      - The account picker is a custom <div role="combobox" id="dropdown-id">, not a
        <select>, so select_option() does not work -- expand it, then click the option.
      - The format chooser is <div role="radio">, not <input type=radio>, and CSV is
        already aria-checked by default.
      - wait_for_load_state("networkidle") NEVER settles here (WF holds long-lived
        connections), so every wait keys off an actual element instead.
    """
    saved = []
    # Tolerate starting from either Account Detail or the download page itself.
    if page.locator("#dropdown-id").count() == 0:
        step("open Download Account Activity")
        page.get_by_role("button", name="Download Account Activity").first.click(timeout=STEP_TIMEOUT)
        page.wait_for_selector("#dropdown-id", timeout=STEP_TIMEOUT)
    else:
        step("already on the download page")

    for export in site["exports"]:
        account = export["account"]
        step(f"select account: {account}")
        combo = page.locator("#dropdown-id")
        if combo.get_attribute("aria-expanded") != "true":
            combo.click(timeout=STEP_TIMEOUT)
        # Option ids are randomised per session (e.g. SPJCNAIK), so match on text.
        page.get_by_role("option", name=re.compile(account, re.I)).first.click(timeout=STEP_TIMEOUT)

        step("verify CSV format selected")
        csv_radio = page.get_by_role("radio", name=re.compile(r"CSV", re.I)).first
        if csv_radio.get_attribute("aria-checked") != "true":
            csv_radio.click(timeout=STEP_TIMEOUT)
        # Date range: WF prefills the last 90 days, which is what we want.
        # ledger_engine dedups on overlap, so re-pulling old rows is harmless.

        step(f"download {account}")
        before = bs.snapshot_downloads()
        try:
            with page.expect_download(timeout=STEP_TIMEOUT) as dl:
                page.get_by_role("button", name="Download").click()
            src = Path(dl.value.path())
        except PWTimeout:
            src = bs.wait_for_new_download(before)

        dest = bs.move_to_inbox(src, export["rename_to"].format(stamp=bs.stamp()))
        print(f"      -> {dest.name}")
        saved.append(dest)
    return saved


def export_costco_citi(page, site) -> list[Path]:
    """Year-to-date export beats pulling statement periods one at a time.

    Partially verified against the live dashboard 2026-07-26:
      - The Your Activity section is LAZY-LOADED. It does not exist in the DOM until
        the page is scrolled down to it, so scrolling is a required step, not a nicety.
      - Citi renders BOTH mobile and desktop variants of each control and hides one
        with CSS, so ids are traps: the visible "I want to..." is a plain
        <div class="dropdown-title"> while <button id="iwanttosc"> is display:none,
        and the visible period label is #timePeriodDropdown-mobile, not
        #timePeriodDropdown. Everything below therefore filters on :visible.
      - Expanding "I want to..." reveals a "View Last Statement" link plus icon-only
        download and print buttons. The download icon is the export trigger.
      - Scoping matters: get_by_role("button", name=/download/i) unscoped matches the
        footer's "GET IT ON Google Play" link and opens a third-party redirect
        interstitial. Always search WITHIN the activity card.

    STILL UNVERIFIED: the Time Period option list (does it literally say "Year to
    date"?) and whatever dialog the download icon opens. Expect to correct these.
    """
    export = site["exports"][0]

    step("scroll to Your Activity (section is lazy-loaded)")
    activity = page.get_by_text(re.compile(r"Your Activity", re.I)).first
    activity.scroll_into_view_if_needed(timeout=STEP_TIMEOUT)
    page.wait_for_timeout(1500)

    # Scope every later lookup to the activity card so footer links can never match.
    card = page.locator("section,div").filter(has=page.get_by_text(re.compile(r"^Transactions$", re.I))).last

    step("set Time Period -> Year to date")
    period = page.locator("[id^=timePeriodDropdown]:visible").first
    period.click(timeout=STEP_TIMEOUT)
    page.wait_for_timeout(800)
    page.get_by_text(re.compile(r"Year to date", re.I)).locator("visible=true").first.click(timeout=STEP_TIMEOUT)
    page.wait_for_timeout(2000)

    step("expand 'I want to...'")
    page.locator("div.dropdown-title:visible").filter(
        has_text=re.compile(r"I want to", re.I)).first.click(timeout=STEP_TIMEOUT)
    page.wait_for_timeout(1000)

    step("click the download icon (scoped to the activity card)")
    before = bs.snapshot_downloads()
    dl_btn = card.get_by_role("button", name=re.compile(r"^download$", re.I)).locator("visible=true").first
    try:
        with page.expect_download(timeout=STEP_TIMEOUT) as dl:
            dl_btn.click(timeout=STEP_TIMEOUT)
        src = Path(dl.value.path())
    except PWTimeout:
        # Citi may raise a format dialog first; CSV is the default selection.
        step("no direct download -- looking for an export dialog")
        confirm = page.get_by_role("button", name=re.compile(r"^(export|download)$", re.I)).locator("visible=true")
        if confirm.count() == 0:
            raise RuntimeError(
                "Download icon produced neither a file nor a recognisable export dialog."
            )
        with page.expect_download(timeout=STEP_TIMEOUT) as dl:
            confirm.last.click(timeout=STEP_TIMEOUT)
        src = Path(dl.value.path())

    dest = bs.move_to_inbox(src, export["rename_to"].format(stamp=bs.stamp()))
    print(f"      -> {dest.name}")
    return [dest]


def export_goldman_sachs(page, site) -> list[Path]:
    """PDF-only product. The statement link opens Chrome's built-in PDF viewer in a NEW
    tab instead of downloading, so the download is triggered from the viewer -- which may
    surface a native OS save dialog Playwright cannot see. Hence the filesystem fallback."""
    export = site["exports"][0]
    # Verified 2026-07-26: no hamburger menu is involved -- a "Statements" nav link is
    # already visible on the dashboard. It is an <a> with no href, so it is NOT exposed
    # as an ARIA link and get_by_role("link") never matches it; match on text instead.
    # NEVER page.reload() here: reloading drops the GS session straight to the login page.
    step("go to Statements")
    page.locator("a:visible").filter(
        has_text=re.compile(r"^\s*Statements\s*$", re.I)).first.click(timeout=STEP_TIMEOUT)
    page.wait_for_load_state("domcontentloaded")

    # The list renders skeleton placeholders first and shows them FOREVER if the session
    # has expired, so wait for real content and re-check auth rather than trusting a sleep.
    step("wait for the statement list to render")
    try:
        page.wait_for_selector("a:has-text('Statement'), td, [class*=row]", timeout=STEP_TIMEOUT)
    except PWTimeout:
        assert_session_alive(page, site["label"])
        raise RuntimeError(
            "Statement list never rendered (still skeletons) but the page is not a login "
            "screen -- GS may be slow, or the list markup changed."
        )
    # Filters default to Account Statements / All Accounts / Last 60 days -- no change needed.

    step("find the most recent statement")
    rows = page.evaluate("""() => [...document.querySelectorAll('a[href*="statements/download"]')]
        .map(a => ({
          href: a.getAttribute('href'),
          name: (a.innerText||'').trim().replace(/\\s+/g,' '),
          row: ((a.closest('tr,[class*=row],li')||{}).innerText||'').replace(/\\s+/g,' '),
        }))""")
    if not rows:
        raise RuntimeError(
            "No statement download links found. The list may still be loading, or the "
            "markup changed (expected <a href*='statements/download'>)."
        )

    def row_date(r):
        m = re.search(r"([A-Z][a-z]{2})\s+(\d{1,2}),?\s*(\d{4})", r["row"])
        if not m:
            return (0, 0, 0)
        months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
                  "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
        mon = months.index(m.group(1)) + 1 if m.group(1) in months else 0
        return (int(m.group(3)), mon, int(m.group(2)))

    latest = max(rows, key=row_date)
    print(f"      {len(rows)} statement(s); newest = {latest['name']!r}")

    # The statement name is itself a direct download URL. Fetching it through the
    # browser's authenticated session avoids Chrome's PDF viewer, any native save
    # dialog, and the Downloads folder -- every fragile part of the original plan.
    step("fetch the PDF through the logged-in session")
    url = urljoin(page.url, latest["href"])
    resp = page.request.get(url, timeout=STEP_TIMEOUT)
    if not resp.ok:
        raise RuntimeError(f"Statement download returned HTTP {resp.status} for {url[:80]}")
    data = resp.body()
    if not data.startswith(b"%PDF"):
        raise RuntimeError(
            f"Downloaded {len(data)} bytes but it is not a PDF (starts with {data[:8]!r}) -- "
            "the session may have expired mid-request."
        )

    dest = bs.save_bytes_to_inbox(data, export["rename_to"].format(stamp=bs.stamp()))
    print(f"      -> {dest.name}  ({len(data):,} bytes; parse with parse_gs_statement.py)")
    return [dest]


FLOWS = {
    "wells_fargo": export_wells_fargo,
    "costco_citi": export_costco_citi,
    "goldman_sachs": export_goldman_sachs,
}


# ---------------------------------------------------------------------------
def run_ledger() -> None:
    """ledger_engine.py already handles backups + Excel-lock detection; just run it.
    Uses sys.executable (the venv) because pandas/openpyxl are not on system python3."""
    for args in (["ledger_engine.py"], ["ledger_engine.py", "--all-months"]):
        print(f"\n{'=' * 70}\n$ {Path(sys.executable).name} {' '.join(args)}\n{'=' * 70}")
        subprocess.run([sys.executable, *args], cwd=bs.REPO_DIR, check=False)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("sites", nargs="*", help="Site keys to pull (default: all enabled)")
    ap.add_argument("--no-ingest", action="store_true", help="Export only; skip ledger_engine.py")
    args = ap.parse_args()

    selected = bs.enabled_sites()
    if args.sites:
        unknown = [s for s in args.sites if s not in selected]
        if unknown:
            raise SystemExit(f"Unknown/disabled site(s): {unknown}\nAvailable: {list(selected)}")
        selected = {k: selected[k] for k in args.sites}

    if not bs.chrome_is_running():
        raise SystemExit(f"Nothing on port {bs.CDP_PORT}. Run open_sites.py first.")

    saved, failed, skipped = [], [], []

    with sync_playwright() as pw:
        browser = pw.chromium.connect_over_cdp(bs.CDP_URL)

        for key, site in selected.items():
            print(f"\n{site['label']}")
            if not confirm_logged_in(site):
                print("  skipped")
                skipped.append(site["label"])
                continue
            try:
                page = find_tab(browser, site["url_match"])
                page.bring_to_front()
                assert_session_alive(page, site["label"])
                saved += FLOWS[key](page, site)
            except Exception as e:
                # Loud, specific failure -- never pretend a step worked.
                print(f"  !! FAILED: {type(e).__name__}: {e}")
                failed.append((site["label"], str(e)))

    print(f"\n{'=' * 70}\nSummary")
    for d in saved:
        print(f"  filed   {d.name}")
    for label in skipped:
        print(f"  skipped {label}")
    for label, err in failed:
        print(f"  FAILED  {label}: {err.splitlines()[0][:90]}")

    if failed and not saved:
        print("\nNothing downloaded -- not running ledger_engine.py.")
        return 1
    if args.no_ingest:
        print("\n--no-ingest set; stopping before ledger_engine.py.")
        return 0
    if saved:
        run_ledger()
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
