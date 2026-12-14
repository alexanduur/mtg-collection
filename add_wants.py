#!/usr/bin/env python3
"""
Adds cards to the Want List sheet of mtg_collection.xlsx from the text of a
"Want list: add ..." GitHub issue (made by the website's "Do I own this?" checker).

Lines look like:   - Card Name
                   - Card Name @ $12.50
                   - 2 Card Name [FIN 345] foil @ $8
Cards already on the list are skipped (a new target price updates the old one).

Usage: python add_wants.py ISSUE_BODY_FILE   (prints a short summary for the issue comment)
"""

import re
import sys
from datetime import datetime, timezone

import openpyxl

XLSX = "mtg_collection.xlsx"
SHEET = "Want List"
HEADERS = ["Card", "Set", "Collector #", "Foil", "Target price", "Notes", "Added"]
LINE = re.compile(r"^\s*[-*]\s+(?:\d+\s*x?\s+)?(?P<name>.+?)"
                  r"(?:\s+\[(?P<set>[A-Za-z0-9]{2,6})\s+(?P<num>[^\]]+)\])?"
                  r"(?P<foil>\s+foil)?"
                  r"(?:\s*@\s*\$?\s*(?P<target>\d+(?:\.\d+)?))?\s*$", re.I)


def main():
    body = open(sys.argv[1], encoding="utf-8").read()
    wanted = []
    for line in body.splitlines():
        m = LINE.match(line)
        if not m:
            continue
        name = m.group("name").strip().strip('"').strip()
        if not name or len(name) > 150:
            continue
        wanted.append({
            "name": name,
            "set": (m.group("set") or "").upper(),
            "num": (m.group("num") or "").strip(),
            "foil": "Y" if m.group("foil") else "",
            "target": float(m.group("target")) if m.group("target") else None,
        })
    if not wanted:
        print("No cards found in the issue, so nothing was added. Use one line per card, like `- Sol Ring @ $2`.")
        return 1

    wb = openpyxl.load_workbook(XLSX)
    if SHEET not in wb.sheetnames:
        ws = wb.create_sheet(SHEET, index=min(2, len(wb.sheetnames)))
        ws.append(HEADERS)
    ws = wb[SHEET]
    header = [str(c.value or "").strip() for c in ws[1]]
    col = {h: i + 1 for i, h in enumerate(header)}
    existing = {}
    for r in range(2, ws.max_row + 1):
        n = ws.cell(r, col["Card"]).value
        if n:
            existing[str(n).strip().lower()] = r

    today = datetime.now(timezone.utc).date()
    added, updated, skipped = [], [], []
    for w in wanted:
        key = w["name"].lower()
        if key in existing:
            r = existing[key]
            if w["target"] is not None:
                ws.cell(r, col["Target price"]).value = w["target"]
                updated.append(f"{w['name']} (target now ${w['target']:.2f})")
            else:
                skipped.append(w["name"])
            continue
        row = [None] * len(header)
        row[col["Card"] - 1] = w["name"]
        row[col["Set"] - 1] = w["set"] or None
        row[col["Collector #"] - 1] = w["num"] or None
        row[col["Foil"] - 1] = w["foil"] or None
        row[col["Target price"] - 1] = w["target"]
        row[col["Added"] - 1] = today
        ws.append(row)
        r = ws.max_row
        ws.cell(r, col["Target price"]).number_format = '"$"#,##0.00'
        ws.cell(r, col["Added"]).number_format = "yyyy-mm-dd"
        existing[key] = r
        added.append(w["name"] + (f" (target ${w['target']:.2f})" if w["target"] is not None else ""))

    if added or updated:
        wb.save(XLSX)
    lines = []
    if added:
        lines.append(f"Added {len(added)} card{'s' if len(added) != 1 else ''} to your want list: " + ", ".join(added) + ".")
    if updated:
        lines.append("Updated: " + ", ".join(updated) + ".")
    if skipped:
        lines.append("Already on the list: " + ", ".join(skipped) + ".")
    print(" ".join(lines))
    with open("/tmp/want_commit_msg.txt", "w", encoding="utf-8") as fh:
        n = len(added)
        fh.write(f"Add {n} card{'s' if n != 1 else ''} to the want list" if n else "Update want list targets")
    return 0 if (added or updated) else 2


if __name__ == "__main__":
    sys.exit(main())
