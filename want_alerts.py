#!/usr/bin/env python3
"""
Want-list price alerts. Reads wants.json (written by build_catalog.py) and the alert
state from the last run, and prints one line per want-list card that has just reached
its target price. The workflow turns each line into a GitHub issue, which the GitHub
app / email delivers as a notification.

A card alerts once when it drops to its target; it can alert again only after it
has gone back above the target.

Usage: python want_alerts.py WANTS_JSON STATE_IN STATE_OUT > alerts.txt
"""

import json
import os
import sys


def main():
    wants_path, state_in, state_out = sys.argv[1:4]
    with open(wants_path, encoding="utf-8") as fh:
        wants = json.load(fh)
    below_before = set()
    if os.path.exists(state_in):
        try:
            with open(state_in, encoding="utf-8") as fh:
                below_before = set(json.load(fh).get("below", []))
        except (OSError, ValueError):
            pass

    below_now = set()
    for w in wants:
        p, tg = w.get("p"), w.get("tg")
        if p is None or tg is None:
            continue
        key = f"{w.get('n')}|{w.get('key')}|{'foil' if w.get('fo') else ''}"
        if p <= tg:
            below_now.add(key)
            if key not in below_before:
                foil = " (foil)" if w.get("fo") else ""
                print(f"{w.get('n')}{foil} is ${p:.2f} — at or below your ${tg:.2f} target "
                      f"({w.get('s')} {w.get('cn')})")

    with open(state_out, "w", encoding="utf-8") as fh:
        json.dump({"below": sorted(below_now)}, fh)


if __name__ == "__main__":
    main()
