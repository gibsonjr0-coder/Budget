#!/usr/bin/env python3
"""
Phase 1: open one tab per ready bank site and hand the browser to J.R. for login.

This script NEVER types credentials and never touches MFA -- it only opens tabs.
It exits immediately; Chrome is spawned detached and stays open for phase 2.

Usage:
    .venv/bin/python open_sites.py
"""

from __future__ import annotations

import sys

import bank_sites as bs


def main() -> int:
    sites = bs.enabled_sites()
    skipped = {k: v for k, v in bs.SITES.items() if not v.get("enabled")}

    if bs.chrome_is_running():
        print(f"Chrome is already listening on port {bs.CDP_PORT} -- reusing it.")
        print("If that's an unrelated Chrome, quit it and re-run.\n")
        # Reusing is not enough: the previous run's windows may all be closed, which
        # leaves Chrome running with no tabs at all. Open any that are missing.
        bs.open_tabs_via_cdp([s["url"] for s in sites.values()])
    else:
        print(f"Launching Chrome (profile: {bs.PROFILE_DIR})\n")
        bs.launch_chrome([s["url"] for s in sites.values()])

    print("Tabs opened -- log into each one yourself:\n")
    for i, site in enumerate(sites.values(), 1):
        print(f"  {i}. {site['label']}")
        print(f"     {site['url']}")
        print(f"     {site['login_hint']}\n")

    for site in skipped.values():
        print(f"  SKIPPED  {site['label']}")
        print(f"           {site.get('disabled_reason', 'disabled')}\n")

    print("=" * 70)
    print("Log in to every site above, including any 2FA prompts.")
    print("Leave the tabs open, then run:\n")
    print("    .venv/bin/python pull_and_ingest.py")
    print("=" * 70)
    return 0


if __name__ == "__main__":
    sys.exit(main())
