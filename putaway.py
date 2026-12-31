"""
Where each card lives in the physical storage, and the "Put away" list for the website.

Storage (photos, Dec 20 2026):
  Box 1   five columns: Red, Blue, Green, White, Black. Each column runs front to back by set
          section, newest set first (Star Trek at the front) and Other at the back; mythics,
          rares and uncommons sit together in a section.
  Box 2   Multi/Hybrid (set sections like Box 1), Colorless and Lands (uncommons and up, then a
          Common divider), and the precon deck boxes. (The Casual section was dropped Dec 21 2026:
          casual-only cards file like any other card.)
  Commons drawers: Green, White, Black, Blue, Red, Multi/Hybrid (each with set sections, newest
          first), the Other box (commons from sets without a section, by colour) and Star Trek (all
          colours). Multi/Hybrid Other commons sit at the back of the Multi/Hybrid drawer. Dec 26
          2026: commons are no longer split into Standard and Modern non-Standard.
  A set's companion / Commander cards file in that set's section (TRC with Star Trek, FIC with
  FIN, MSC with MSH...), whatever their legality.

storage_spot(rec, order) -> {"g": label, "k": [rank...], "t": tag} for a Collection-style row.
build_putaway(...) -> what changed since the last put-away, as a list of physical moves.
"""

import io
import json
import os
import re
import subprocess

# set code -> the box section it files in (companion / Commander / bonus sets file with their main set)
SECTION_ALIAS = {
    "TRC": "TRK",
    "FIC": "FIN", "FCA": "FIN", "PFIN": "FIN",
    "MSC": "MSH", "MAR": "MSH",
    "TLE": "TLA",
    "SOA": "SOS", "SOC": "SOS",
    "ECC": "ECL", "FRC": "FRA", "HOC": "HOB", "TMC": "TMT", "SPE": "SPM", "EOC": "EOE", "FDC": "FDN",
}
SECTION_NAME = {"TRK": "Star Trek", "FRA": "Reality Fracture", "HOB": "Hobbit", "MSH": "Marvel (MSH)",
                "SOS": "Strixhaven (SOS)", "TMT": "Turtles (TMT)", "ECL": "Lorwyn Eclipsed", "TLA": "Avatar (TLA)",
                "SPM": "Spider-Man", "EOE": "Edge of Eternities", "FIN": "Final Fantasy", "FDN": "Foundations",
                "Other": "Other"}
BOX1 = ["Red", "Blue", "Green", "White", "Black"]
CASUAL_ORDER = ["Red", "Blue", "Green", "White", "Black", "Multi/Hybrid", "Colorless", "Lands"]
DRAWERS = ["Green", "White", "Black", "Blue", "Red", "Multi/Hybrid",
           "Modern non-Standard (gone)", "Other box", "Star Trek"]
# order inside a box section, top of the pile / front to back: mythics, then rares, then uncommons
# (each Z -> A), the same way he enters cards; commons are kept apart
RARITY_IX = {"M": 0, "R": 1, "U": 2, "C": 3, "S": 1, "B": 1}
RARITY_WORD = {"M": "Mythic", "R": "Rare", "U": "Uncommon", "C": "Common"}

# Precon tabs whose cards are NOT kept together any more
BROKEN_UP_PRECONS = {"primo zimone", "ff cloud", "ff sephiroth"}


def _split(v):
    return [x.strip() for x in str(v or "").split(",") if x.strip()]


def _rarity(v):
    r = str(v or "").strip().upper()[:1]
    return r if r in RARITY_IX else "R"


def _colour(rec):
    c = str(rec.get("Color") or "").strip()
    if c.lower().startswith("multi"):
        return "Multi/Hybrid"
    return c if c in BOX1 else "Colorless"


def section_of(rec, sections, alias=SECTION_ALIAS):
    sets = []
    for s in _split(rec.get("Set")):
        s = alias.get(s.upper(), s.upper())
        if s not in sets:
            sets.append(s)
    if "FDN" in sets and "FDN" in sections:
        return "FDN"              # another set's printing merged with an FDN printing files in FDN
    for s in sets:
        if s in sections:
            return s
    return "Other"


def storage_spot(rec, order, rules="new"):
    """Where a card of this Collection-style row lives. order = box sections, newest first.
    rules="old" gives the layout before Dec 20 2026 (no MSH section, casual cards always in
    Casual, only TLE/SOA/SOC filed with their main set), for the re-filing list."""
    if rules == "old":
        sections = [s for s in order if s != "MSH"]
        alias = {"TLE": "TLA", "SOA": "SOS", "SOC": "SOS"}
    else:
        sections, alias = list(order), SECTION_ALIAS
    sec = section_of(rec, sections, alias)
    si = sections.index(sec) if sec in sections else 99
    sname = SECTION_NAME.get(sec, sec)
    rar = _rarity(rec.get("Rarity"))
    ri = RARITY_IX[rar]
    common = rar == "C"
    legal = str(rec.get("Legality") or "").strip().lower()
    casual = legal == "casual"
    col = _colour(rec)
    typ = str(rec.get("Type") or "")
    is_land = "Land" in typ.split("\u2014")[0].split()

    def casual_box(sub):
        return {"g": f"Box 2 \u00b7 Casual \u00b7 {sub}", "k": [1, 3, CASUAL_ORDER.index(sub), ri], "t": RARITY_WORD[rar]}

    # Dec 21 2026: the Casual section is gone; casual-only cards file like any other card
    # (lands -> Lands, colorless -> Colorless, the rest -> their set's section or Other)
    no_casual = rules == "new"
    if is_land:
        if casual and not no_casual:
            return casual_box("Lands")
        return {"g": "Box 2 \u00b7 Lands" + (" \u00b7 commons" if common else ""), "k": [1, 2, 1 if common else 0, ri],
                "t": RARITY_WORD[rar]}
    if col == "Colorless":
        if casual and not no_casual:
            return casual_box("Colorless")
        return {"g": "Box 2 \u00b7 Colorless" + (" \u00b7 commons" if common else ""), "k": [1, 1, 1 if common else 0, ri],
                "t": RARITY_WORD[rar]}
    # casual-only cards: in their set's section when the set has one (new rules), else Casual
    if casual and rules == "old":
        return casual_box(col)
    if common:
        if sec == "TRK":
            return {"g": "Commons \u00b7 Star Trek drawer", "k": [2, 8, 0, CASUAL_ORDER.index(col)], "t": col}
        if sec != "Other" and not (rules == "old" and legal == "modern"):
            d = DRAWERS.index(col)
            return {"g": f"Commons \u00b7 {col} drawer \u00b7 {sname}", "k": [2, d, si, 0], "t": ""}
        if rules == "new":
            # Dec 26 2026: one Other box for the five colours, whatever the format; gold / hybrid stay in their drawer
            if col == "Multi/Hybrid":
                return {"g": f"Commons \u00b7 {col} drawer \u00b7 {sname}", "k": [2, DRAWERS.index(col), si, 0], "t": ""}
            return {"g": f"Commons \u00b7 Other box \u00b7 {col}", "k": [2, 7, BOX1.index(col), 0], "t": ""}
        if legal in ("modern", "casual"):
            return {"g": "Commons \u00b7 Modern non-Standard drawer", "k": [2, 6, 0, CASUAL_ORDER.index(col)], "t": col}
        return {"g": "Commons \u00b7 Other (Standard) drawer", "k": [2, 7, 0, CASUAL_ORDER.index(col)], "t": col}
    if col == "Multi/Hybrid":
        return {"g": f"Box 2 \u00b7 Multi/Hybrid \u00b7 {sname}", "k": [1, 0, si, ri], "t": RARITY_WORD[rar]}
    return {"g": f"Box 1 \u00b7 {col} \u00b7 {sname}", "k": [0, BOX1.index(col), si, ri], "t": RARITY_WORD[rar]}


# ----------------------------------------------------------------------------
# Put away: what moved since the last time everything was filed
# ----------------------------------------------------------------------------

STATE_FILE = "putaway_state.json"
DISPLAY = "Box display window"        # cards shown in the windows on the fronts of the boxes (state file "display")
BASICS = {"plains", "island", "swamp", "mountain", "forest", "wastes"}
BINDER_LATER = "Binder later (on hold)"      # same label as HOLD_TO in build_catalog.py


def _git(repo, *args):
    return subprocess.run(["git", *args], cwd=repo, check=True, capture_output=True).stdout


def _when(t):
    """An ISO time as a number, so times with different offsets compare correctly (None if blank)."""
    from datetime import datetime
    try:
        return datetime.fromisoformat(str(t)).timestamp()
    except ValueError:
        return None


def _norm_num(n):
    n = str(n or "").strip()
    return n.lstrip("0") or n


def _front(name):
    return str(name or "").split(" // ")[0].strip().lower()


def _pairs(set_field, num_field):
    ss, ns = [x.upper() for x in _split(set_field)], [_norm_num(x) for x in _split(num_field)]
    if not ns:
        return [(ss[0] if ss else "", "")]
    return [(ss[i] if i < len(ss) else (ss[0] if ss else ""), n) for i, n in enumerate(ns)]


def _rows(ws):
    it = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else "" for h in next(it)]
    for r in it:
        yield {h: (r[i] if i < len(r) else None) for i, h in enumerate(header) if h}


def _owned(wb):
    """{(front name, SET, num): [copies, row]} from Collection + Pending (pending cards are in hand too)."""
    out = {}
    for sheet, pend in (("Collection", False), ("Pending", True)):
        if sheet not in wb.sheetnames:
            continue
        for rec in _rows(wb[sheet]):
            if not rec.get("Card"):
                continue
            try:
                q = int(rec.get("Qty"))
            except (TypeError, ValueError):
                q = 1
            s, n = _pairs(rec.get("Set"), rec.get("Collector #"))[0]
            k = (_front(rec["Card"]), s, n)
            e = out.setdefault(k, [0, dict(rec, _pending=pend)])
            e[0] += q
    return out


def _deck_copies(decks, keep):
    """{deck sheet: {(front, SET, num): [copies, pulled, name]}} for the decks keep() accepts."""
    out = {}
    for d in decks:
        if not keep(d):
            continue
        per = out.setdefault(d["sheet"], {})
        for part in ("main", "side"):
            for c in d.get(part) or []:
                if c.get("noset"):
                    continue              # basic lands aren't tracked
                s, n = _pairs(c.get("s"), c.get("cn"))[0]
                k = (_front(c["n"]), s, n)
                e = per.setdefault(k, [0, str(c.get("pulled") or ""), c["n"]])
                e[0] += int(c.get("q") or 1)
    return out


def _binder_slots(wb):
    """{slot number: (front name, name, SET, num, qty)} from the Chocobo Binder sheet."""
    out = {}
    if "Chocobo Binder" not in wb.sheetnames:
        return out
    for rec in _rows(wb["Chocobo Binder"]):
        name, slots = rec.get("Card"), str(rec.get("Slots") or "").strip()
        m = re.match(r"^(\d+)(?:\s*-\s*(\d+))?$", slots)
        if not name or not m or str(name).startswith("--"):
            continue
        s, n = _pairs(rec.get("Set"), rec.get("Collector #"))[0]
        try:
            q = int(rec.get("Qty"))
        except (TypeError, ValueError):
            q = 1
        for sl in range(int(m.group(1)), int(m.group(2) or m.group(1)) + 1):
            out[sl] = (_front(name), str(name).strip(), s, n, q)
    return out


def _net_by_name(delta):
    """Drop changes that only relabel a printing (one printing down, another of the same card up)."""
    by = {}
    for k, d in delta.items():
        by.setdefault(k[0], []).append((k, d))
    out = {}
    for name, lst in by.items():
        pos = sorted([[k, d] for k, d in lst if d > 0], key=lambda x: -x[1])
        neg = sorted([[k, -d] for k, d in lst if d < 0], key=lambda x: -x[1])
        for p in pos:
            for q in neg:
                c = min(p[1], q[1])
                p[1] -= c
                q[1] -= c
        for k, d in pos:
            if d:
                out[k] = d
        for k, d in neg:
            if d:
                out[k] = -d
    return out


def _pulled_kind(pulled):
    p = str(pulled or "").strip()
    low = p.lower()
    if "shared with" in low:
        return "shared", re.sub(r"(?i)^.*?shared with\s*", "", p).split("(")[0].strip()
    base = p.split(" \u00b7 ")[0].strip()
    if low.startswith("chocobo binder"):
        return "binder", ""
    if not base or re.match(r"(?i)^(boxes|loose|box)\b", base):
        return "box", ""
    return "precon", re.sub(r"(?i)\s*precon$", "", base.split("(")[0].strip())


def build_putaway(bc, xlsx_path, wb_head, decks_head, by_key, by_name, by_name_all, order):
    repo = os.path.dirname(os.path.abspath(xlsx_path)) or "."
    fname = os.path.basename(xlsx_path)
    state_path = os.path.join(repo, STATE_FILE)
    try:
        with open(state_path, encoding="utf-8") as fh:
            state = json.load(fh)
    except (OSError, ValueError):
        return None
    since = state.get("since")
    binder_later = set(state.get("binder_later") or [])
    display = set(state.get("display") or [])
    try:
        base_sha = _git(repo, "log", "-1", f"--before={since}", "--format=%H", "--", fname).decode().strip()
        head_sha = _git(repo, "log", "-1", "--format=%H", "--", fname).decode().strip()
    except Exception as exc:
        print(f"  put away: no history ({exc})")
        return None
    if not base_sha:
        print("  put away: no commit before the start time")
        return None

    import openpyxl
    wb_base = openpyxl.load_workbook(io.BytesIO(_git(repo, "show", f"{base_sha}:{fname}")), data_only=True)
    decks_base = bc.enrich_decks(bc.parse_decks(wb_base), by_key, by_name, by_name_all)

    # ---- where every copy physically is, before and after ----
    kept = lambda d: (bc.is_formed(d) or bc.is_precon(d)) and d["sheet"].lower() not in BROKEN_UP_PRECONS
    label = lambda sheet: sheet[: -len(" Commander")] if sheet.endswith(" Commander") else sheet

    def where(wb, decks):
        """{name: {location: [copies, printing key]}} plus the binder slots and the owned rows."""
        owned = _owned(wb)
        slots = _binder_slots(wb)
        loc = {}

        def put(name, l, q, key):
            e = loc.setdefault(name, {}).setdefault(l, [0, key])
            e[0] += q

        used = {}          # printing key -> copies placed outside the boxes
        from_binder, from_precon, shared = {}, {}, {}
        precon_sheets = [d["sheet"] for d in decks if kept(d) and bc.is_precon(d)]
        for d in decks:
            if not kept(d):
                continue
            for c in (d.get("main") or []) + (d.get("side") or []):
                if c.get("noset") or _front(c["n"]) in BASICS:
                    continue              # basic lands aren't tracked, even when a tab gives their printing
                s, n = _pairs(c.get("s"), c.get("cn"))[0]
                key, name, q = (_front(c["n"]), s, n), _front(c["n"]), int(c.get("q") or 1)
                if bc.is_precon(d):
                    put(name, f"Precon \u00b7 {d['sheet']}", q, key)
                    used[key] = used.get(key, 0) + q
                    continue
                kind, who = _pulled_kind(c.get("pulled"))
                if kind == "shared":
                    shared.setdefault(name, [set(), key, str(c.get("pulled") or "")])[0].add(label(d["sheet"]))
                    continue
                put(name, f"Deck \u00b7 {label(d['sheet'])}", q, key)
                used[key] = used.get(key, 0) + q
                if kind == "binder":
                    from_binder[name] = from_binder.get(name, 0) + q
                elif kind == "precon":
                    sh = next((x for x in precon_sheets if x.lower().startswith(who.lower()) or who.lower() in x.lower()), None)
                    if sh:
                        from_precon[(name, sh)] = from_precon.get((name, sh), 0) + q
        for name, (who, key, pulled) in shared.items():
            put(name, "Deck \u00b7 " + " + ".join(sorted(who)) + " (one shared copy)", 1, key)
            used[key] = used.get(key, 0) + 1
            kind = _pulled_kind(pulled.split(" \u00b7 ")[0])[0]
            if kind == "binder":
                from_binder[name] = from_binder.get(name, 0) + 1
            elif kind == "precon":
                who2 = _pulled_kind(pulled.split(" \u00b7 ")[0])[1]
                sh = next((x for x in precon_sheets if x.lower().startswith(who2.lower()) or who2.lower() in x.lower()), None)
                if sh:
                    from_precon[(name, sh)] = from_precon.get((name, sh), 0) + 1
        # a precon copy that a built deck borrowed is in the deck, not the precon box
        for (name, sh), q in from_precon.items():
            e = loc.get(name, {}).get(f"Precon \u00b7 {sh}")
            if e:
                t = min(q, e[0])
                e[0] -= t
                used[e[1]] = used.get(e[1], 0) - t
        # a printing listed in more places than you own it (e.g. one copy written into two precon tabs):
        # the extra precon listings aren't real copies
        for name, ls in loc.items():
            for l, e in sorted(ls.items(), key=lambda kv: kv[0], reverse=True):
                k = e[1]
                over = used.get(k, 0) - owned.get(k, [0])[0]
                if over > 0 and l.startswith("Precon") and e[0] > 0:
                    t = min(over, e[0])
                    e[0] -= t
                    used[k] -= t
        # the binder holds what built decks haven't taken out (a deck copy keeps its pocket, empty)
        bq, bkey = {}, {}
        for sl in sorted(slots):
            nm, full, s, n, q = slots[sl]
            bq[nm] = bq.get(nm, 0) + q
            bkey.setdefault(nm, (nm, s, n))
        for nm, q in bq.items():
            phys = max(0, q - from_binder.get(nm, 0))
            if phys:
                put(nm, "Chocobo Binder", phys, bkey[nm])
                k = bkey[nm] if bkey[nm] in owned else next((k for k in owned if k[0] == nm), bkey[nm])
                used[k] = used.get(k, 0) + phys
        # cards in the display windows on the box fronts (one copy each, when it isn't somewhere else)
        for k, (q, rec) in owned.items():
            if f"{k[1]} {k[2]}" in display and q - used.get(k, 0) > 0:
                put(k[0], DISPLAY, 1, k)
                used[k] = used.get(k, 0) + 1
        # everything else is in the boxes / drawers, at each printing's spot
        totals = {}
        for k, (q, rec) in owned.items():
            totals[k[0]] = totals.get(k[0], 0) + q
        # more copies placed than owned (a deck copy taken from the binder but recorded as "Boxes"):
        # the binder pocket is the one that's really empty
        for name, ls in loc.items():
            over = sum(v[0] for v in ls.values()) - totals.get(name, 0)
            e = ls.get("Chocobo Binder")
            if over > 0 and e and e[0] > 0:
                e[0] -= min(over, e[0])
        for name, tot in totals.items():
            placed = sum(v[0] for v in loc.get(name, {}).values())
            box_left = tot - placed
            mine = sorted(((k, v) for k, v in owned.items() if k[0] == name), key=lambda kv: -kv[1][0])
            share = {}
            for k, (q, rec) in mine:              # printings not used elsewhere first
                f = min(max(0, q - used.get(k, 0)), box_left)
                if f > 0:
                    share[k] = f
                    box_left -= f
            if box_left > 0 and mine:             # the counts don't line up exactly: put the rest with the main printing
                share[mine[0][0]] = share.get(mine[0][0], 0) + box_left
            for k, f in share.items():
                sp = storage_spot(owned[k][1], order)
                put(name, sp["g"], f, k)
                spots[sp["g"]] = sp["k"]
        return loc, owned, slots, totals

    spots = {}
    loc_b, own_b, sl_b, tot_b = where(wb_base, decks_base)
    loc_h, own_h, sl_h, tot_h = where(wb_head, decks_head)
    new_precons = [d["sheet"] for d in decks_head if kept(d) and bc.is_precon(d)
                   and not any(e["sheet"] == d["sheet"] for e in decks_base)]

    # the binder itself may have been brought up to date later than the boxes (state file "binder_since",
    # e.g. a full re-sort): its pockets are then compared with that day's layout, and cards that went into
    # or came out of it before then count as done
    if _when(state.get("binder_since")) and _when(state["binder_since"]) > (_when(since) or 0):
        mid_sha = _git(repo, "log", "-1", f"--before={state['binder_since']}", "--format=%H", "--", fname).decode().strip()
        wb_mid = openpyxl.load_workbook(io.BytesIO(_git(repo, "show", f"{mid_sha}:{fname}")), data_only=True)
        decks_mid = bc.enrich_decks(bc.parse_decks(wb_mid), by_key, by_name, by_name_all)
        loc_m, own_m, sl_m, tot_m = where(wb_mid, decks_mid)
        in_b = lambda loc, n: loc.get(n, {}).get("Chocobo Binder", [0])[0]
        for name in {v[0] for v in sl_b.values()} | {v[0] for v in sl_m.values()}:
            if in_b(loc_b, name) == in_b(loc_m, name):
                continue
            ls = loc_m.get(name, {})
            loc_b[name] = ls
            fresh = {k: [v[0], v[1]] for k, v in own_m.items() if k[0] == name}
            for sh in new_precons:           # a precon bought since the start is counted on its own below
                e = ls.get(f"Precon \u00b7 {sh}")
                if e and e[1] in fresh:
                    fresh[e[1]][0] -= e[0]
            for k in [k for k in own_b if k[0] == name]:
                del own_b[k]
            own_b.update(fresh)
            tot_b[name] = sum(v[0] for v in fresh.values())
        sl_b = sl_m

    rows_h = {k: v[1] for k, v in own_h.items()}
    rows_b = {k: v[1] for k, v in own_b.items()}

    first_slot_h, first_slot_b = {}, {}
    for k in sorted(sl_h):
        first_slot_h.setdefault(sl_h[k][0], k)
    for k in sorted(sl_b):
        first_slot_b.setdefault(sl_b[k][0], k)

    def slot_label(sl):
        return f"Chocobo Binder p.{(sl - 1) // 9 + 1} #{(sl - 1) % 9 + 1}"

    # ---- which batch brought each new copy (walk the commits since the start), so a booster or deck
    #      you bought stays together as one stack: a Pending batch keeps its batch name; cards added
    #      straight into Collection are named after that change ----
    log = _git(repo, "log", "--reverse", "--format=%H%x09%cI%x09%s", f"{base_sha}..HEAD", "--", fname).decode().strip().splitlines()

    def split_counts(wb):
        coll, pend = {}, {}
        for sheet, out in (("Collection", coll), ("Pending", pend)):
            if sheet not in wb.sheetnames:
                continue
            for rec in _rows(wb[sheet]):
                if not rec.get("Card"):
                    continue
                try:
                    q = int(rec.get("Qty"))
                except (TypeError, ValueError):
                    q = 1
                k = (_front(rec["Card"]),) + _pairs(rec.get("Set"), rec.get("Collector #"))[0]
                e = out.setdefault(k, [0, ""])
                e[0] += q
                if sheet == "Pending":
                    e[1] = str(rec.get("Batch") or "")
        return coll, pend

    def batch_label(msg, when):
        m = re.match(r"(?i)add \d+ cards? from (.+)$", msg)
        if m:
            return m.group(1).strip()
        try:
            from datetime import datetime
            d = datetime.fromisoformat(when)
            day = f"{d:%b} {d.day}"
        except ValueError:
            day = ""
        if msg.lower().startswith("add"):
            return f"Cards added {day}"        # everything added straight in on one day is one stack
        return f"{msg.split(' (')[0]} ({day})"

    src = {}
    pb = split_counts(wb_base)
    prev_c, prev_p = pb
    for line in log[-80:]:
        sha, when, msg = line.split("\t", 2)
        try:
            wbx = openpyxl.load_workbook(io.BytesIO(_git(repo, "show", f"{sha}:{fname}")), read_only=True, data_only=True)
            cur_c, cur_p = split_counts(wbx)
            wbx.close()
        except Exception:
            continue
        for k, (q, batch) in cur_p.items():            # went onto Pending: that batch
            if q > prev_p.get(k, [0])[0] and k not in src:
                src[k] = batch
        for k, (q, _) in cur_c.items():
            grew = q - prev_c.get(k, [0])[0]
            left_pending = prev_p.get(k, [0])[0] - cur_p.get(k, [0])[0]
            if grew > 0 and k not in src:
                if left_pending > 0:                     # added from Pending: its batch
                    src[k] = prev_p[k][1]
                else:
                    src[k] = batch_label(msg, when)
        prev_c, prev_p = cur_c, cur_p
    by_name_src = {}
    for k, v in src.items():
        by_name_src.setdefault(k[0], v)
    src_of = lambda k: src.get(k) or by_name_src.get(k[0], "") if k else ""

    def card_json(name, s, n, q):
        card = bc.resolve(name, s, n, by_key, by_name, by_name_all)
        j = bc.to_card_json(str(name).strip(), card, q)
        if not j["s"]:
            j["s"] = s
        if not j["cn"]:
            j["cn"] = n
        return {k: j[k] for k in ("n", "s", "cn", "q", "r", "c", "p", "i", "th", "t")}

    def display_name(key):
        rec = rows_h.get(key) or rows_b.get(key)
        if rec and rec.get("Card"):
            return str(rec["Card"]).strip()
        for sl in (sl_h, sl_b):
            for v in sl.values():
                if v[0] == key[0]:
                    return v[1]
        return key[0]

    def spot_k(label_, key):
        """Rank of this card's own spot (section, then rarity group) when the label is a box / drawer spot."""
        if label_ not in spots:
            return None
        rec = rows_h.get(key) or rows_b.get(key) if key else None
        if rec:
            sp = storage_spot(rec, order)
            if sp["g"] == label_:
                return sp["k"]
        return spots[label_]

    # ---- the moves: for each card, copies leave some places and arrive at others ----
    GONE = "Leaves the collection (traded / given away)"

    def rank(l):
        if l.startswith("Deck"):
            return 0
        if l == "Chocobo Binder":
            return 1
        if l.startswith("Precon"):
            return 2
        return 3

    items, held = [], {}              # held: copies waiting for the binder, by the box spot they skip
    for name in sorted(set(loc_b) | set(loc_h) | set(tot_b) | set(tot_h)):
        b, h = loc_b.get(name, {}), loc_h.get(name, {})
        sources, dests = [], []
        for l in set(b) | set(h):
            if any(l == f"Precon \u00b7 {s}" for s in new_precons):
                continue            # a precon bought since the start is still sealed together
            d = h.get(l, [0])[0] - b.get(l, [0])[0]
            if d < 0:
                sources.append([l, -d, b[l][1]])
            elif d > 0:
                dests.append([l, d, h[l][1]])
        newq = tot_h.get(name, 0) - tot_b.get(name, 0)
        newq -= sum(h.get(f"Precon \u00b7 {s}", [0])[0] for s in new_precons)
        if newq > 0:
            # one source per printing that went up (the precon bought since the start keeps its own)
            grown = {k: own_h[k][0] - own_b.get(k, [0])[0] for k in own_h if k[0] == name}
            for sh in new_precons:
                for nm2, ls in loc_h.items():
                    e = ls.get(f"Precon \u00b7 {sh}")
                    if nm2 == name and e and e[1] in grown:
                        grown[e[1]] -= e[0]
            left = newq
            for k, g in sorted(grown.items(), key=lambda kv: -kv[1]):
                if g > 0 and left > 0:
                    sources.append(["new", min(g, left), k])
                    left -= min(g, left)
            if left > 0:
                sources.append(["new", left, None])
        elif newq < 0:
            gk = next((k for k in own_b if k[0] == name and own_b[k][0] > own_h.get(k, [0])[0]), None)
            dests.append([GONE, -newq, gk])
        if not sources:
            continue
        # copies leaving a deck / the binder / a precon with no new place recorded go back home:
        # their binder pocket if the card has one, else their box spot
        spare = sum(x[1] for x in sources if x[0] != "new") - sum(x[1] for x in dests)
        if spare > 0:
            k0 = next((x[2] for x in sources if x[2]), None) or next((k for k in own_h if k[0] == name), None)
            if name in first_slot_h:
                dests.append(["Chocobo Binder", spare, k0])
            elif k0 and (rows_h.get(k0) or rows_b.get(k0)):
                sp = storage_spot(rows_h.get(k0) or rows_b.get(k0), order)
                spots[sp["g"]] = sp["k"]
                dests.append([sp["g"], spare, k0])
        if not dests:
            continue
        dests.sort(key=lambda x: (rank(x[0]), x[0]))
        for dst in dests:
            # cards headed for a deck come from what's new first, then another deck, the binder, a precon, the box
            order_src = sorted(sources, key=lambda x: (0 if (dst[2] and x[2] == dst[2]) else 1,
                                                       0 if x[0] == "new" else 1 + rank(x[0]), x[0]))
            for srcx in order_src:
                if dst[1] <= 0:
                    break
                if srcx[1] <= 0:
                    continue
                q = min(dst[1], srcx[1])
                dst[1] -= q
                srcx[1] -= q
                key = srcx[2] or dst[2]   # the copy you pick up
                frm, to = srcx[0], dst[0]
                fslot = slot = None
                if frm == "Chocobo Binder":
                    fslot = first_slot_b.get(name) or first_slot_h.get(name)
                    frm = slot_label(fslot) if fslot else frm
                if to == "Chocobo Binder":
                    slot = first_slot_h.get(name) or first_slot_b.get(name)
                    to = slot_label(slot) if slot else to
                kind = "new" if frm == "new" else ("gone" if to == GONE else "move")
                note = ""
                decks_of = lambda l: set(re.sub(r"\s*\(one shared copy\)$", "", l[7:]).split(" + ")) if l.startswith("Deck") else set()
                if kind == "move" and (decks_of(frm) & decks_of(to)):
                    kind = "info"
                    stay = sorted(decks_of(frm) & decks_of(to))
                    note = (f"No move: the copy stays in the {' or '.join(stay)} deck box"
                            + (", and the decks now share it." if "shared" in to else "."))
                elif kind == "move" and frm.startswith("Precon") and to.startswith("Precon"):
                    note = ("The records now say a deck uses the other precon's copy. "
                            "Only move it if the card is in the wrong deck box.")
                rec = rows_h.get(key) or rows_b.get(key)
                # new cards that qualify for the binder but have no pocket yet (state file "binder_later"):
                # they wait in the Binder later stack instead of going into a box
                if kind == "new" and f"{key[1]} {key[2]}" in binder_later and to.startswith(("Box", "Commons")):
                    held[(to, name)] = held.get((to, name), 0) + q
                    to = BINDER_LATER
                    note = (f"Joins your other copy: {slot_label(first_slot_h[name])}" if name in first_slot_h
                            else "Goes in the binder; its pocket isn't picked yet")
                items.append({
                    "id": f"{kind}|{name}|{key[1]}|{key[2]}|{frm}|{to}",
                    "c": card_json(display_name(key), key[1], key[2], q), "q": q, "from": frm, "to": to,
                    "fk": spot_k(srcx[0], key), "tk": None if to == BINDER_LATER else spot_k(dst[0], key), "kind": kind, "note": note,
                    "src": src_of(key) if kind == "new" else "", "slot": slot, "fslot": fslot,
                    "pend": bool((rec or {}).get("_pending")) and kind == "new",
                })
    items = [i for i in items if i["to"] != DISPLAY]      # the owner puts these in the windows himself
    # binder pockets that move with no change in count
    for name, sl in first_slot_h.items():
        was = first_slot_b.get(name)
        if was and was != sl:
            q = min(loc_b.get(name, {}).get("Chocobo Binder", [0])[0], loc_h.get(name, {}).get("Chocobo Binder", [0])[0])
            if q:
                key = (name, sl_h[sl][2], sl_h[sl][3])
                items.append({"id": f"pocket|{name}|{was}|{sl}", "c": card_json(sl_h[sl][1], key[1], key[2], q), "q": q,
                              "from": slot_label(was), "to": slot_label(sl), "fk": None, "tk": None, "kind": "move",
                              "note": "Moves to another pocket", "src": "", "slot": sl, "fslot": was, "pend": False})
    # a deck row marked "still to pull (page P, slot S)": that's where its copy comes from
    for d in decks_head:
        if not kept(d):
            continue
        for c in (d.get("main") or []) + (d.get("side") or []):
            p = str(c.get("pulled") or "")
            if not re.search(r"(?i)still to pull", p):
                continue
            to = f"Deck \u00b7 {label(d['sheet'])}"
            for it in items:
                if _front(it["c"]["n"]) == _front(c["n"]) and it["to"] != to and it["to"].startswith("Deck") \
                        and it["from"].startswith("Chocobo Binder"):
                    it["note"] = (f"The deck tab says: {p}. The copy for {it['to'][7:]} is already there, "
                                  f"so this one from the binder goes to {label(d['sheet'])}.")
                    it["to"] = to
                    it["id"] += "|topull"
    # cards coming out of a precon: their place in the deck list, so you can go through the stack in order
    for d in decks_base:
        if not bc.is_precon(d):
            continue
        frm = f"Precon \u00b7 {d['sheet']}"
        # a sealed precon comes in collector-number order (FDC 187, 188, 189 ...)
        for it in items:
            if it["from"] == frm:
                m = re.match(r"\d+", str(it["c"]["cn"] or ""))
                it["ord"] = int(m.group()) if m else 9999
                it["ordl"] = f'{it["c"]["s"]} {it["c"]["cn"]}'

    precon_notes = [{"sheet": sh, "q": sum(v.get(f"Precon \u00b7 {sh}", [0])[0] for v in loc_h.values())}
                    for sh in new_precons]

    # ---- binder pockets that changed (for the spread pictures) ----
    pockets = {}
    for sl in set(sl_b) | set(sl_h):
        b, h = sl_b.get(sl), sl_h.get(sl)
        if b == h:
            continue
        if b and h and b[0] == h[0] and b[4] == h[4]:
            continue
        kind = "in" if not b else ("out" if not h else ("qty" if b[0] == h[0] else "swap"))
        pockets[sl] = {"kind": kind,
                       "was": card_json(b[1], b[2], b[3], b[4]) if b else None,
                       "now": card_json(h[1], h[2], h[3], h[4]) if h else None}

    # a full binder re-sort (state file "binder_resort": when) is refilled page by page from the binder map,
    # so cards that only change pocket aren't listed one by one in that round
    # (once "binder_since" says that re-sort was done, later pocket changes are listed again)
    if (_when(state.get("binder_resort")) or 0) > max(_when(since) or 0, _when(state.get("binder_since")) or 0):
        items = [i for i in items if not (i["from"].startswith("Chocobo Binder") and i["to"].startswith("Chocobo Binder"))]

    # ---- re-filing for the new layout (MSH section, companion cards with their set) ----
    refile = []
    filing_now = dict(held)
    # copies filed in earlier rounds went straight to their new spot (state file "refiled": "spot|name" -> copies)
    for k, q in (state.get("refiled") or {}).items():
        spot, name = k.rsplit("|", 1)
        filing_now[(spot, name)] = filing_now.get((spot, name), 0) + q
    for it in items:
        k = (it["to"], _front(it["c"]["n"]))
        filing_now[k] = filing_now.get(k, 0) + it["q"]
    if not state.get("refile_done"):
        for name, locs in loc_h.items():
            for l, (q, key) in locs.items():
                q -= filing_now.get((l, name), 0)       # being filed there in this round already
                if q <= 0 or l == DISPLAY or l.startswith(("Deck", "Precon", "Chocobo Binder")):
                    continue
                rec = rows_h.get(key)
                if not rec or rec.get("_pending"):
                    continue
                old = storage_spot(rec, order, "old")
                if old["g"] == l:
                    continue
                # the two old "other commons" drawers were merged in one go, so they aren't listed card by card
                if old["g"].startswith(("Commons \u00b7 Modern non-Standard", "Commons \u00b7 Other (Standard)")) \
                        and (l.startswith("Commons \u00b7 Other box") or l.endswith("drawer \u00b7 Other")):
                    continue
                refile.append({"c": card_json(rec["Card"], key[1], key[2], q), "q": q,
                               "from": old["g"], "to": l, "tk": storage_spot(rec, order)["k"], "fk": old["k"],
                               "id": f"refile|{name}|{key[1]}|{key[2]}"})

    # ---- the card already sitting next to each one (so you can see where it slots in) ----
    def sort_key(name):
        return re.sub(r"[^a-z0-9 ]", "", _front(name))

    arriving = {}                     # (spot, name) -> copies being filed there now
    for it in items + refile:
        if it.get("kind") in ("info",):
            continue
        k = (it["to"], _front(it["c"]["n"]))
        arriving[k] = arriving.get(k, 0) + it["q"]
    wanted = {it["to"] for it in items + refile if not it["to"].startswith(("Deck", "Chocobo Binder", "Leaves", "Precon"))}
    in_spot = {}                      # spot -> [(sort key, name, key, copies already there)]
    for name, locs in loc_h.items():
        for l, (q, key) in locs.items():
            if l in wanted and q > 0:
                there = q - arriving.get((l, name), 0)
                if there > 0:
                    rec = rows_h.get(key) or rows_b.get(key) or {}
                    in_spot.setdefault(l, []).append((sort_key(display_name(key)), display_name(key), key, there,
                                                      RARITY_IX[_rarity(rec.get("Rarity"))]))
    for l in in_spot:
        in_spot[l].sort()
    thumbs = {}

    def thumb(nm, key):
        if key not in thumbs:
            j = card_json(nm, key[1], key[2], 1)
            thumbs[key] = [nm, j["s"], j["cn"], j["th"] or j["i"]]
        return thumbs[key]

    for it in items + refile:
        lst = in_spot.get(it["to"])
        if not lst:
            continue
        me = sort_key(it["c"]["n"])
        rr = RARITY_IX[_rarity((it["c"].get("r") or "R")[:1])]
        same = [e for e in lst if e[0] == me]
        # order front to back: rarity group (uncommons, rares, mythics), then Z -> A by name
        pos = lambda e: (e[4], tuple(-ord(ch) for ch in e[0]) + (1,))
        mine = (rr, tuple(-ord(ch) for ch in me) + (1,))
        earlier = sorted([e for e in lst if e[0] != me and pos(e) < mine], key=pos, reverse=True)
        later = sorted([e for e in lst if e[0] != me and pos(e) > mine], key=pos, reverse=True)
        nb = {}
        if same:
            nb["same"] = sum(e[3] for e in same)
        if earlier:
            nb["after"] = thumb(earlier[0][1], earlier[0][2])     # the card right in front of it
        if later:
            nb["before"] = thumb(later[-1][1], later[-1][2])      # the card right behind it
        it["nb"] = nb

    head_time = _git(repo, "log", "-1", "--format=%cI", "--", fname).decode().strip()
    base_msg = _git(repo, "log", "-1", "--format=%s", base_sha).decode().strip()
    out = {"since": since, "base": base_sha[:7], "baseMsg": base_msg, "head": head_sha[:7], "headTime": head_time,
           "commits": [l.split("\t", 1)[1] for l in log], "items": items, "pockets": pockets,
           "precons": precon_notes, "refile": refile}
    print(f"  put away: {len(items)} item(s) since {since}, {len(pockets)} binder pocket(s) changed, "
          f"{len(refile)} card(s) to re-file")
    return out
