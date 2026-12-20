#!/usr/bin/env python3
"""
Takes cards off the "Want List" sheet once the owner has them.

A want row is removed when a card just added to the collection has the SAME ARTWORK
(Scryfall illustration_id) as the printing on that row - e.g. getting J22 208 Leonin Warleader
clears a PM19 23p row (same art) but keeps an SLD 22 row (different art). A row with no set /
number ("any printing") is cleared by any copy of that card. If the artwork of either printing
isn't known, only the exact same set + number counts.

Used by add_pending.py; for cards added straight into Collection run:
    python want_cleanup.py ORACLE_JSON SET NUM [SET NUM ...]
(writes mtg_collection.xlsx and prints what was taken off the list)
"""

import json
import sys

import openpyxl

XLSX = "mtg_collection.xlsx"
WANT = "Want List"


def load_art(oracle_path):
    """{"SET NUM": (name, illustration_id or None)} from scryfall_oracle_trimmed.json."""
    try:
        with open(oracle_path, encoding="utf-8") as f:
            doc = json.load(f)
    except (OSError, ValueError):
        return {}
    cards = doc.get("cards", doc)
    return {k: (v.get("name", ""), v.get("art")) for k, v in cards.items()}


def _names(name):
    name = str(name or "").strip().lower()
    return {name, name.split(" // ")[0]}


def _num(n):
    n = str(n or "").strip()
    return n.lstrip("0") or n


def remove_owned_wants(wb, added, art):
    """added: list of (name, SET, num) just added. Deletes matching Want List rows; returns descriptions."""
    if WANT not in wb.sheetnames or not added:
        return []
    ws = wb[WANT]
    header = [str(c.value or "").strip() for c in ws[1]]
    ix = {h: i for i, h in enumerate(header)}
    if "Card" not in ix:
        return []
    got = []
    for name, set_, num in added:
        key = f"{str(set_).upper()} {_num(num)}"
        got.append((_names(name), key, (art.get(key) or (None, None))[1]))
    removed = []
    for r in range(ws.max_row, 1, -1):
        row = [c.value for c in ws[r]]
        wname = row[ix["Card"]]
        if not wname:
            continue
        wset = str(row[ix["Set"]] or "").strip().upper() if "Set" in ix else ""
        wnum = _num(row[ix["Collector #"]]) if "Collector #" in ix else ""
        wkey = f"{wset} {wnum}" if wset and wnum else ""
        wart = (art.get(wkey) or (None, None))[1] if wkey else None
        for names, key, a in got:
            if not (_names(wname) & names):
                continue
            if not wkey or wkey == key or (wart and a and wart == a):
                foil = " foil" if "Foil" in ix and str(row[ix["Foil"]] or "").strip().lower() in ("y", "yes", "true", "1", "foil") else ""
                removed.append(f"{wname}" + (f" [{wkey}]" if wkey else "") + foil)
                ws.delete_rows(r)
                break
    removed.reverse()
    return removed


def main():
    oracle, pairs = sys.argv[1], sys.argv[2:]
    if not pairs or len(pairs) % 2:
        print(__doc__)
        return 1
    art = load_art(oracle)
    added = []
    for s, n in zip(pairs[::2], pairs[1::2]):
        name = (art.get(f"{s.upper()} {_num(n)}") or ("", None))[0]
        added.append((name, s.upper(), n))
    wb = openpyxl.load_workbook(XLSX)
    removed = remove_owned_wants(wb, added, art)
    if removed:
        wb.save(XLSX)
        print("Taken off the want list: " + "; ".join(removed))
    else:
        print("Nothing on the want list matched.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
