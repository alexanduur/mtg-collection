#!/usr/bin/env python3
"""
Applies a "Deck edit: <sheet name>" GitHub issue (made in the website's My decks tab)
to that deck's sheet in mtg_collection.xlsx.

Lines it reads (everything else in the issue is ignored):
    - out: Card Name
    - in: Card Name [SET NUM]   ("out" and "in" can start with a number, e.g. "- in: 4 Plains"; basic lands need no set)
    - built: yes | no   (yes = physically put together from owned cards; no = taken apart / list only)
    - commander: Card Name   (sets the Deck Info "Commander(s)" line; the card itself comes in with an "in" line)
    - companion: Card Name [SET NUM]   (sets the Deck Info "Companion" line; takes the card out of the 100 if it's there)
Only decks laid out as a flat list (Qty | Card | Set | Collector # | ... | Deck Info) can be edited.
Edits change the main deck; a sideboard (rows under a "SIDEBOARD" row in column A) is kept as it is.
The Deck Info panel in columns K-L is left exactly where it is.

Usage: python edit_deck.py "SHEET NAME" ISSUE_BODY_FILE   (prints a summary for the issue comment)
"""

import re
import sys

import openpyxl

XLSX = "mtg_collection.xlsx"
LINE = re.compile(r"^\s*[-*]\s+(?P<op>out|in|companion|commander|built)\s*:\s*(?:(?P<qty>\d+)\s*x?\s+)?(?P<name>.+?)"
                  r"(?:\s+\[(?P<set>[A-Za-z0-9]{2,6})\s+(?P<num>[^\]]+)\])?\s*$", re.I)
BASICS = {"plains": "Plains", "island": "Island", "swamp": "Swamp", "mountain": "Mountain", "forest": "Forest", "wastes": ""}
CARD_COLS = 10          # A-J: Qty, Card, Set, Collector #, Color, Mana, Rarity, Type, Legality, Pulled from


def norm(x):
    return str(x or "").split(" // ")[0].strip().lower()


def main():
    sheet, body_path = sys.argv[1], sys.argv[2]
    body = open(body_path, encoding="utf-8").read()
    ops = []
    for line in body.splitlines():
        m = LINE.match(line)
        if m:
            ops.append({"op": m.group("op").lower(), "qty": int(m.group("qty") or 1), "name": m.group("name").strip(),
                        "set": (m.group("set") or "").upper(), "num": (m.group("num") or "").strip()})
    if not ops:
        print("No changes found in the request, so the deck wasn't changed.")
        return 1

    wb = openpyxl.load_workbook(XLSX)
    if sheet not in wb.sheetnames:
        print(f"There's no deck tab called “{sheet}”, so nothing was changed.")
        return 1
    ws = wb[sheet]
    header = [c.value for c in ws[1]]
    if header[:2] != ["Qty", "Card"]:
        print(f"“{sheet}” isn't a simple deck list, so it can't be edited this way. Ask Claude instead.")
        return 1

    # the deck's card rows (columns A-J), in order
    # (a "SIDEBOARD" row in column A starts the sideboard: those rows are kept as they are, after the 100)
    rows, side, in_side = [], [], False
    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, CARD_COLS + 1)]
        if str(vals[0] or "").strip().lower() == "sideboard":
            in_side = True
            continue
        if vals[1]:
            (side if in_side else rows).append(vals)

    # where a card comes from, for "Pulled from"
    binder_names = set()
    if "Chocobo Binder" in wb.sheetnames:
        bs = wb["Chocobo Binder"]
        bh = [c.value for c in bs[1]]
        ci = bh.index("Card") if "Card" in bh else 2
        for r in bs.iter_rows(min_row=2, values_only=True):
            if r[ci] and not str(r[ci]).startswith("--"):
                binder_names.add(norm(r[ci]))
    coll = wb["Collection"]
    ch = [c.value for c in coll[1]]
    cix = {h: i for i, h in enumerate(ch)}
    coll_rows = [r for r in coll.iter_rows(min_row=2, values_only=True) if r[cix["Card"]]]
    uses_pulled = header[9] == "Pulled from"

    # every printing held by a precon tab or a built deck, to say where a newly added copy comes from
    def deck_rows(name):
        out = []
        for sh in wb.sheetnames:
            if sh == sheet:
                continue
            w = wb[sh]
            h = [c.value for c in w[1]]
            if h[:2] != ["Qty", "Card"]:
                continue
            src = ""
            for r in w.iter_rows(min_row=2, values_only=True):
                if len(r) > 11 and str(r[10] or "").strip().lower() == "source":
                    src = str(r[11] or "").lower()
            kind = "precon" if src.startswith("purchased precon") else ("built" if src.startswith("built from owned") else "")
            if not kind:
                continue
            for r in w.iter_rows(min_row=2, values_only=True):
                if r[1] and norm(r[1]) == norm(name):
                    out.append((kind, sh, str(r[2] or "").upper(), str(r[3] or ""), int(r[0] or 1),
                                str(r[9] or "") if len(r) > 9 else ""))
        return out

    def origin(name, set_, num, row_qty):
        held = deck_rows(name)
        mine = [h for h in held if h[2] == set_ and h[3] == num]
        precons = [h for h in mine if h[0] == "precon"]
        builts = [h for h in mine if h[0] == "built"]
        taken = {}
        for b in builts:
            o = b[5].split(" \u00b7 ")[0].strip()
            taken[o] = taken.get(o, 0) + b[4]
        loose = row_qty - sum(h[4] for h in precons) - sum(b[4] for b in builts if b[5].split(" \u00b7 ")[0].strip() not in {p[1] for p in precons})
        if loose > 0 or not precons:
            return "Chocobo Binder" if norm(name) in binder_names else "Boxes"
        for p_ in precons:
            if p_[4] - taken.get(p_[1], 0) > 0:
                return p_[1]
        return precons[0][1]

    done, problems = [], []
    companion = None
    commander = None
    built = None
    for op in ops:
        if op["op"] == "built":
            built = op["name"].strip().lower().startswith("y")
            done.append("built" if built else "taken apart")
            continue
        if op["op"] == "commander":
            commander = op["name"]
            done.append(f"commander: {op['name']}")
            continue
        if op["op"] == "companion":
            # a companion lives outside the 100
            for vals in rows:
                if norm(vals[1]) == norm(op["name"]):
                    vals[0] = 0
            rows = [v for v in rows if (v[0] or 0) > 0]
            companion = op
            done.append(f"companion: {op['name']}")
            continue
        if op["op"] == "out":
            left = op["qty"]
            for vals in rows:
                if left and vals[1] and norm(vals[1]) == norm(op["name"]):
                    q = int(vals[0] or 1)
                    take = min(q, left)
                    vals[0] = q - take
                    left -= take
            if left == op["qty"]:
                problems.append(f"{op['name']} wasn't in the deck")
            else:
                gone = op["qty"] - left
                done.append(f"− {str(gone) + ' ' if gone > 1 else ''}{op['name']}")
            rows = [v for v in rows if (v[0] or 0) > 0]
        elif norm(op["name"]) in BASICS and not op["set"]:
            # basic lands aren't tracked in the collection, so add as many as asked
            existing = next((v for v in rows if norm(v[1]) == norm(op["name"])), None)
            if existing:
                existing[0] = int(existing[0] or 0) + op["qty"]
            else:
                sub = BASICS[norm(op["name"])]
                rows.append([op["qty"], op["name"], None, None, "Colorless", "\u2014", "C",
                             "Basic Land" + (f" \u2014 {sub}" if sub else ""), "Standard", "Basic lands (not tracked)"])
            done.append(f"+ {str(op['qty']) + ' ' if op['qty'] > 1 else ''}{op['name']}")
        else:
            match = None
            for r in coll_rows:
                if norm(r[cix["Card"]]) != norm(op["name"]):
                    continue
                sets = [s.strip().upper() for s in str(r[cix["Set"]] or "").split(",")]
                nums = [n.strip() for n in str(r[cix["Collector #"]] or "").split(",")]
                if not op["set"] or (op["set"] in sets and (not op["num"] or op["num"] in nums)):
                    match = r
                    break
            if match is None:
                problems.append(f"{op['name']}{' [' + op['set'] + ' ' + op['num'] + ']' if op['set'] else ''} isn't in the collection")
                continue
            set_ = op["set"] or str(match[cix["Set"]] or "").split(",")[0].strip()
            num = op["num"] or str(match[cix["Collector #"]] or "").split(",")[0].strip()
            existing = next((v for v in rows if norm(v[1]) == norm(op["name"]) and str(v[2]) == set_ and str(v[3]) == num), None)
            if existing:
                existing[0] = int(existing[0] or 0) + op["qty"]
            else:
                pulled = origin(op["name"], set_.upper(), num, int(match[cix["Qty"]] or 1)) if uses_pulled else None
                rows.append([op["qty"], match[cix["Card"]], set_, num, match[cix["Color"]], match[cix["Mana"]],
                             match[cix["Rarity"]], match[cix["Type"]], match[cix["Legality"]], pulled])
            done.append(f"+ {match[cix['Card']]} ({set_} {num})")

    if commander:
        lead = next((v for v in rows if norm(v[1]) == norm(commander)), None)
        if lead is None:
            problems.append(f"{commander} isn't in the deck, so it can't be the commander")
            done = [d for d in done if not d.startswith("commander: ")]
            commander = None
        else:
            rows = [lead] + [v for v in rows if v is not lead]

    if not done:
        print("Nothing changed: " + "; ".join(problems) + ".")
        return 2

    # write the card rows back in place; the Deck Info panel (K-L) isn't touched
    out_rows = rows + ([["SIDEBOARD"] + [None] * (CARD_COLS - 1)] + side if side else [])
    last = max(ws.max_row, len(out_rows) + 1)
    for i in range(last - 1):
        r = i + 2
        vals = out_rows[i] if i < len(out_rows) else [None] * CARD_COLS
        for c in range(CARD_COLS):
            ws.cell(r, c + 1).value = vals[c]
    total = sum(int(v[0] or 0) for v in rows)
    if built is not None:
        info_rows = [r for r in range(2, ws.max_row + 2) if ws.cell(r, 11).value]
        row = next((r for r in info_rows if str(ws.cell(r, 11).value).strip().lower() == "source"), None)
        if row is None:
            row = (max(info_rows) + 1) if info_rows else 2
            ws.cell(row, 11).value = "Source"
        ws.cell(row, 12).value = "Built from owned cards (binder, boxes and precons)" if built else "List only (not built yet)"
    if companion:
        label = companion["name"] + (f" ({companion['set']} {companion['num']})" if companion["set"] else "") + " \u2014 outside the 100"
        info_rows = [r for r in range(2, ws.max_row + 2) if ws.cell(r, 11).value]
        row = next((r for r in info_rows if str(ws.cell(r, 11).value).strip().lower() == "companion"), None)
        if row is None:
            row = (max(info_rows) + 1) if info_rows else 2
            ws.cell(row, 11).value = "Companion"
        ws.cell(row, 12).value = label
    if commander:
        info_rows = [r for r in range(2, ws.max_row + 2) if ws.cell(r, 11).value]
        row = next((r for r in info_rows if str(ws.cell(r, 11).value).strip().lower() == "commander(s)"), None)
        if row is None:
            row = (max(info_rows) + 1) if info_rows else 2
            ws.cell(row, 11).value = "Commander(s)"
        ws.cell(row, 12).value = commander
    # keep a "Total Cards" line in the Deck Info panel in step
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(r, 11).value or "").strip().lower() == "total cards":
            ws.cell(r, 12).value = total
    wb.save(XLSX)

    print(f"Updated {sheet}: " + ", ".join(done) + f". The deck now has {total} cards."
          + (" Not done: " + "; ".join(problems) + "." if problems else ""))
    with open("/tmp/deck_commit_msg.txt", "w", encoding="utf-8") as fh:
        outs = [d[2:] for d in done if d.startswith("−")]
        ins = [d[2:].split(" (")[0] for d in done if d.startswith("+")]
        comp = [d[len("companion: "):] for d in done if d.startswith("companion: ")]
        same = [n for n in ins if n in outs]
        outs = [n for n in outs if n not in same]
        ins = [n for n in ins if n not in same]
        short = lambda xs: ", ".join(xs) if len(xs) <= 12 else ", ".join(xs[:10]) + f" and {len(xs) - 10} more"
        if "built" in done and len(done) == 1:
            fh.write(f"{sheet}: physically put together (cards out of the binder and boxes)")
        elif "taken apart" in done and len(done) == 1:
            fh.write(f"{sheet}: taken apart (cards go back to the binder and boxes)")
        elif same and not outs and not ins and not comp:
            fh.write(f"{sheet}: different printing of {', '.join(same)}")
        elif comp and not outs and not ins:
            fh.write(f"{sheet}: {comp[0]} is now the companion")
        elif outs and ins:
            fh.write(f"{sheet}: swap {short(outs)} for {short(ins)}")
        elif ins:
            fh.write(f"{sheet}: add {short(ins)}")
        elif outs:
            fh.write(f"{sheet}: remove {short(outs)}")
        else:
            fh.write(f"{sheet}: {commander} is now the commander")
    return 0


if __name__ == "__main__":
    sys.exit(main())
