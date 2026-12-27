#!/usr/bin/env python3
"""
Applies an "Add to collection: <batch>" GitHub issue (made on the website's What's new tab after
the owner has checked a Pending batch) to mtg_collection.xlsx.

Lines it reads (everything else in the issue is ignored):
    - add: QTY Card Name [SET NUM]          (optionally followed by "foil")
    - add: QTY [SET NUM]                    (short form for very long batches)
    - skip: Card Name [SET NUM]             (left out on purpose; just dropped from Pending)

Each card goes into Collection following the sheet's conventions (one row per printing; a copy of a
printing already on file adds to its count; a new printing of a card already owned gets an
"Other printing owned" note; foils get a "Foil: SET NUM" note). The batch's rows are then removed
from the Pending sheet and the Summary formulas are stretched to the new last row.

Card details (name, rarity, colours, type, legality) come from the reference lookup CSV.

Want List rows for the same artwork are then taken off the list (want_cleanup.py), if the oracle
JSON (with "art" ids) is passed as a fourth argument.

Usage: python add_pending.py "BATCH" ISSUE_BODY_FILE LOOKUP_CSV [ORACLE_JSON]   (prints a summary for the issue comment;
       writes the commit message to /tmp/pending_commit_msg.txt)
"""

import csv
import re
import sys

import openpyxl

from want_cleanup import load_art, remove_owned_wants

XLSX = "mtg_collection.xlsx"
PENDING = "Pending"
LINE = re.compile(r"^\s*[-*]\s+(?P<op>add|skip)\s*:\s*(?:(?P<qty>\d+)\s*x?\s+)?(?P<name>.*?)\s*"
                  r"\[(?P<set>[A-Za-z0-9]{2,6})\s+(?P<num>[^\]]+)\]\s*(?P<foil>foil)?\s*$", re.I)
COLOR = {"W": "White", "U": "Blue", "B": "Black", "R": "Red", "G": "Green"}
WUBRG = "WUBRG"


def colour_of(mana, ci):
    """Colour and Mana columns. Colour follows the mana cost (a mono-coloured cost with extra identity
    colours, e.g. flashback or a DFC back face, stays mono); lands and cost-less cards use identity."""
    syms = re.findall(r"\{([^}]+)\}", mana or "")
    cols, hybrid_only = [], bool(syms)
    for s in syms:
        parts = [p for p in s.split("/") if p in WUBRG]
        for p in parts:
            if p not in cols:
                cols.append(p)
        if parts and "/" not in s:
            hybrid_only = False
    if not syms or not cols:
        cols = [c for c in WUBRG if c in (ci or "")]
        hybrid_only = False
    cols = sorted(set(cols), key=WUBRG.index)
    if not cols:
        return "Colorless", "—"
    if len(cols) == 1:
        return COLOR[cols[0]], cols[0]
    if hybrid_only and all("/" in s for s in syms if any(c in s for c in WUBRG)):
        return "Multicolor Hybrid", "/".join(cols)
    return "Multicolor", "+".join(cols)


def main():
    batch, body_path, lookup_path = sys.argv[1], sys.argv[2], sys.argv[3]
    body = open(body_path, encoding="utf-8").read()
    adds, skips = [], []
    for line in body.splitlines():
        m = LINE.match(line)
        if not m:
            continue
        item = {"qty": int(m.group("qty") or 1), "name": m.group("name").strip(), "set": m.group("set").upper(),
                "num": m.group("num").strip(), "foil": bool(m.group("foil"))}
        (adds if m.group("op").lower() == "add" else skips).append(item)
    if not adds:
        print("No cards to add were found in the request, so nothing changed.")
        return 1

    lookup = {}
    by_name = {}
    with open(lookup_path, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            lookup[(r["set"].upper(), r["num"].lstrip("0") or r["num"])] = r
            by_name.setdefault(r["name"].lower(), r)

    wb = openpyxl.load_workbook(XLSX)
    ws = wb["Collection"]
    header = [c.value for c in ws[1]]
    ix = {h: i for i, h in enumerate(header)}
    need = ["Color", "Mana", "Rarity", "Card", "Set", "Qty", "Legality", "Notes", "Collector #", "Type"]
    if any(h not in ix for h in need):
        print("The Collection sheet's columns aren't what this script expects, so nothing changed. Ask Claude.")
        return 1

    # colours already set on the Pending sheet win (e.g. a double-faced card filed by its front face)
    pend_col = {}
    if PENDING in wb.sheetnames:
        prow = list(wb[PENDING].iter_rows(values_only=True))
        pix = {h: i for i, h in enumerate(prow[0])} if prow else {}
        if all(h in pix for h in ("Batch", "Color", "Mana", "Set", "Collector #")):
            for r in prow[1:]:
                if str(r[pix["Batch"]] or "").strip() == batch.strip() and r[pix["Color"]]:
                    pend_col[(str(r[pix["Set"]]).upper(), str(r[pix["Collector #"]]))] = (r[pix["Color"]], r[pix["Mana"]])

    problems, done = [], []
    by_key_name = {}
    adds.sort(key=lambda a: a["foil"])      # plain copies first, so a foil added on top can say how many are foil
    for a in adds:
        ref = lookup.get((a["set"], a["num"].lstrip("0") or a["num"]))
        if not ref and a["name"]:
            # set/number unknown: trust the name, keep the set/number the owner gave
            ref = by_name.get(a["name"].lower())
            if ref:
                ref = dict(ref, set=a["set"], num=a["num"])
        if not ref:
            problems.append(f"{a['name'] or '?'} [{a['set']} {a['num']}] wasn't found in the card data")
            continue
        name = ref["name"]
        by_key_name[(a["set"], a["num"].lstrip("0") or a["num"])] = name
        # same printing already on file? add to it
        hit = None
        for row in ws.iter_rows(min_row=2):
            if str(row[ix["Card"]].value or "").strip() == name and str(row[ix["Set"]].value or "").upper() == a["set"] \
                    and a["num"] in [x.strip() for x in str(row[ix["Collector #"]].value or "").split(",")]:
                hit = row
                break
        foil_note = f"Foil: {a['set']} {a['num']}"
        if hit:
            foil_note += f" x{a['qty']}"     # only some copies of this row are foil, so give the count
            hit[ix["Qty"]].value = int(hit[ix["Qty"]].value or 0) + a["qty"]
            if a["foil"]:
                old = str(hit[ix["Notes"]].value or "")
                hit[ix["Notes"]].value = (old + ". " if old else "") + foil_note
            done.append(f"{a['qty']} {name} ({a['set']} {a['num']}, now {hit[ix['Qty']].value})")
            continue
        others = [f"{r[ix['Set']]} {r[ix['Collector #']]}" for r in ws.iter_rows(min_row=2, values_only=True)
                  if str(r[ix["Card"]] or "").strip() == name]
        notes = []
        if a["foil"]:
            notes.append(foil_note)
        if others:
            notes.append(("Other printing owned: " if len(others) == 1 else "Other printings owned: ") + ", ".join(others))
        colour, mana = pend_col.get((a["set"], a["num"])) or colour_of(ref.get("mana"), ref.get("ci"))
        legality = "Standard" if ref.get("std") == "Y" else ("Modern" if ref.get("mod") == "Y" else "Casual")
        values = {"Color": colour, "Mana": mana, "Rarity": (ref.get("rarity") or "")[:1].upper(), "Card": name,
                  "Set": a["set"], "Qty": a["qty"], "Legality": legality, "Notes": ". ".join(notes) or None,
                  "Collector #": a["num"], "Type": (ref.get("type") or "").split(" — ")[0]}
        row = [None] * len(header)
        for h, v in values.items():
            row[ix[h]] = v
        ws.append(row)
        done.append(f"{a['qty']} {name} ({a['set']} {a['num']})")

    if problems:
        print("Nothing was added, because some cards couldn't be matched: " + "; ".join(problems) +
              ". Fix them on the website and send the list again.")
        return 1

    # drop this batch from Pending
    if PENDING in wb.sheetnames:
        ps = wb[PENDING]
        ph = [c.value for c in ps[1]]
        bcol = ph.index("Batch") + 1 if "Batch" in ph else 1
        for r in range(ps.max_row, 1, -1):
            if str(ps.cell(r, bcol).value or "").strip() == batch.strip():
                ps.delete_rows(r)

    # stretch the Summary formulas to the new last row
    last = ws.max_row
    if "Summary" in wb.sheetnames:
        for row in wb["Summary"].iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("=") and "Collection!" in cell.value:
                    cell.value = re.sub(r"(Collection!\$?[A-J]\$?\d+:\$?[A-J]\$?)\d+", lambda m: m.group(1) + str(last), cell.value)

    # take cards he now has off the Want List (same artwork only)
    unwanted = []
    if len(sys.argv) > 4:
        got = [(by_key_name.get((a["set"], a["num"].lstrip("0") or a["num"])) or a["name"], a["set"], a["num"]) for a in adds]
        unwanted = remove_owned_wants(wb, got, load_art(sys.argv[4]))

    wb.save(XLSX)
    total = sum(a["qty"] for a in adds)
    with open("/tmp/pending_commit_msg.txt", "w", encoding="utf-8") as f:
        f.write(f"Add {total} card{'s' if total != 1 else ''} from {batch}\n")
    msg = f"Added {total} card{'s' if total != 1 else ''} to your collection: " + "; ".join(done) + "."
    if unwanted:
        msg += " Taken off your want list: " + "; ".join(unwanted) + "."
    if skips:
        msg += " Left out: " + ", ".join(f"{s['name']} [{s['set']} {s['num']}]" for s in skips) + "."
    print(msg)
    return 0


if __name__ == "__main__":
    sys.exit(main())
