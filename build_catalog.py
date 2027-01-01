#!/usr/bin/env python3
"""
Build a visual, filterable HTML catalog of the MTG collection - plus a
viewer for every deck tab in the workbook, and an in-browser deck builder.

Card data comes from Scryfall's bulk-data API and is cached locally, so it
stays current without you saving any JSON by hand. The first run downloads
the "Default Cards" file (about 80 MB compressed); later runs reuse the
cache until Scryfall publishes a newer one.

Inputs:
  mtg_collection.xlsx    - the whole workbook. The Collection sheet is what
                            you own; every other sheet shaped like a deck
                            list is picked up automatically and shown in
                            the "My decks" tab of the page. A sheet named
                            "Chocobo Binder" becomes the binder tab.
  (card data)             - downloaded and cached automatically

Output:
  mtg_catalog.html        - one self-contained file, open it in any browser

Reference files (from the same Scryfall download, written next to the
workbook unless --ref-dir says otherwise):
  mtg_lookup_1.csv              - set, num, name, rarity, ci, mana, type,
                                  std, mod, owned. Paper printings only.
                                  Rewritten every run (owned comes from the
                                  Collection sheet); left alone if unchanged.
  scryfall_oracle_trimmed.json  - rules text etc. for every English printing,
                                  keyed "SET NUM"; double-faced cards keep
                                  each face separately under "faces".
  scryfall_prices.json          - name, rarity, usd / usd_foil and promo /
                                  digital flags, under the same "SET NUM" keys,
                                  so it joins straight onto the oracle file.
  The two JSON files are only rebuilt when Scryfall publishes new data.
  card_images.json              - picture links for every printing you own
                                  (Collection sheet), keyed "SET NUM". Rewritten
                                  each run if anything changed, so new cards get
                                  pictures as soon as you add them.

Usage:
  python3 build_catalog.py                     # normal run
  python3 build_catalog.py --refresh           # force a fresh download
  python3 build_catalog.py --offline           # use the cache, never download
  python3 build_catalog.py --no-ref            # skip the reference files
  python3 build_catalog.py --ref-dir "D:\\MTG"   # put the reference files elsewhere
  python3 build_catalog.py --xlsx other.xlsx --out other.html

Requires: openpyxl  (pip install openpyxl).  Everything else is standard library.
"""

import argparse
import base64
import csv
import gzip
import io
import json
import os
import re
import sys
import urllib.request
from datetime import datetime, timezone

try:
    import openpyxl
except ImportError:
    sys.exit("openpyxl is required.  Install it with:  pip install openpyxl")

BULK_INDEX = "https://api.scryfall.com/bulk-data"
BULK_TYPE = "default_cards"   # every English printing: images, prices, legalities
CACHE_NAME = "scryfall_cache.jsonl.gz"
STAMP_NAME = "scryfall_cache.stamp"
UA = "PersonalMTGCatalog/1.2"

LOOKUP_CSV = "mtg_lookup_1.csv"
ORACLE_JSON = "scryfall_oracle_trimmed.json"
PRICES_JSON = "scryfall_prices.json"
IMAGES_JSON = "card_images.json"
REF_STAMP = "reference_files.stamp"   # kept in the cache dir

SKIP_SHEETS = {"collection", "summary", "chocobo binder", "want list"}


# ----------------------------------------------------------------------------
# Scryfall bulk data
# ----------------------------------------------------------------------------

def fetch_json(url):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        return json.load(resp)


def bulk_entry():
    index = fetch_json(BULK_INDEX)
    for entry in index.get("data", []):
        if entry.get("type") == BULK_TYPE:
            return entry
    raise RuntimeError(f"No {BULK_TYPE!r} entry in the Scryfall bulk-data index.")


def cache_is_current(cache_dir, entry):
    stamp = os.path.join(cache_dir, STAMP_NAME)
    cache = os.path.join(cache_dir, CACHE_NAME)
    if not (os.path.exists(stamp) and os.path.exists(cache)):
        return False
    with open(stamp, encoding="utf-8") as fh:
        return fh.read().strip() == str(entry.get("updated_at", "")).strip()


def download_bulk(cache_dir, entry):
    url = entry.get("jsonl_download_uri") or entry.get("download_uri")
    if not url:
        raise RuntimeError("Bulk entry has no download URL.")
    cache = os.path.join(cache_dir, CACHE_NAME)
    tmp = cache + ".part"

    size_mb = (entry.get("compressed_size") or 0) / 1e6
    print(f"  downloading {entry.get('name')} "
          f"({size_mb:.0f} MB) published {str(entry.get('updated_at',''))[:10]}")

    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=300) as resp, open(tmp, "wb") as out:
        got = 0
        while True:
            chunk = resp.read(1 << 20)
            if not chunk:
                break
            out.write(chunk)
            got += len(chunk)
            if size_mb:
                print(f"\r  {min(100, got / (size_mb * 1e6) * 100):5.1f}%", end="", flush=True)
        print()

    os.replace(tmp, cache)
    with open(os.path.join(cache_dir, STAMP_NAME), "w", encoding="utf-8") as fh:
        fh.write(str(entry.get("updated_at", "")))
    return cache


def iter_cards(cache_path):
    opener = gzip.open if cache_path.endswith(".gz") else open
    with opener(cache_path, "rt", encoding="utf-8") as fh:
        first = fh.read(1)
        fh.seek(0)
        if first == "[":
            for card in json.load(fh):
                yield card
        else:
            for line in fh:
                line = line.strip().rstrip(",")
                if line and line not in ("[", "]"):
                    yield json.loads(line)


def ensure_cache(cache_dir, refresh=False, offline=False):
    cache = os.path.join(cache_dir, CACHE_NAME)
    if offline:
        if not os.path.exists(cache):
            sys.exit("No cached card data yet. Run once without --offline first.")
        print("  using the cached copy (offline)")
        return cache

    try:
        entry = bulk_entry()
    except Exception as exc:
        if os.path.exists(cache):
            print(f"  couldn't reach Scryfall ({exc}); using the cached copy")
            return cache
        sys.exit(f"Couldn't reach Scryfall and there's no cache yet: {exc}")

    if not refresh and cache_is_current(cache_dir, entry):
        print(f"  cache is current (Scryfall published {str(entry['updated_at'])[:10]})")
        return cache

    return download_bulk(cache_dir, entry)


# ----------------------------------------------------------------------------
# Index the bulk data down to the fields the page needs
# ----------------------------------------------------------------------------

def slim(card):
    images = card.get("image_uris") or {}
    if not images and card.get("card_faces"):
        images = (card["card_faces"][0].get("image_uris") or {})

    oracle = card.get("oracle_text")
    if not oracle and card.get("card_faces"):
        oracle = "\n\u2014\n".join(
            f"{f.get('name','')}: {f.get('oracle_text','')}".strip(": ")
            for f in card["card_faces"] if f.get("oracle_text"))

    mana = card.get("mana_cost")
    if not mana and card.get("card_faces"):
        mana = " // ".join(f.get("mana_cost", "") for f in card["card_faces"]).strip(" /")

    prices = card.get("prices") or {}
    return {
        "name": card.get("name", ""),
        "set": str(card.get("set", "")).upper(),
        "num": str(card.get("collector_number", "")),
        "rarity": card.get("rarity", ""),
        "mana": mana or "",
        "type": card.get("type_line", ""),
        "legal": card.get("legalities") or {},
        "oracle": oracle or "",
        "usd": prices.get("usd"),
        "usd_foil": prices.get("usd_foil"),
        "img_small": images.get("small"),
        "img_normal": images.get("normal"),
        # two-sided card: its back has its own picture (same address with /back/ instead of /front/)
        "back": len(card.get("card_faces") or []) > 1 and bool((card["card_faces"][1].get("image_uris") or {}).get("normal")),
        "digital": bool(card.get("digital")),
        "cmc": card.get("cmc"),
        "ci": "".join(c for c in "WUBRG" if c in (card.get("color_identity") or [])),
        "fa": bool(card.get("full_art")),
        "rel": card.get("released_at") or "",
        "fin": card.get("finishes") or [],
        "st": card.get("set_type") or "",
        # not a real playable copy: gold-bordered (World Championship / Pro Tour decks), oversized,
        # or a collector-only set (Collectors' Edition, 30th Anniversary Edition)
        "np": bool(card.get("border_color") == "gold" or card.get("oversized")
                   or card.get("set_type") == "memorabilia"),
    }


def build_index(cache_path, ref=None):
    """Index every printing three ways: by (set, number), cheapest per name,
    and every non-digital printing per name (for matching a deck row's set).
    If a ReferenceBuilder is passed, it sees every card in the same pass."""
    by_key, by_name, by_name_all = {}, {}, {}
    digital_names = set()          # names seen on a digital-only (Arena / MTGO) printing
    real_names = set()             # names of actual cards (not tokens, emblems, art cards...)
    total = 0
    for card in iter_cards(cache_path):
        if card.get("lang") not in (None, "en"):
            continue
        if ref is not None:
            ref.add(card)
        s = slim(card)
        total += 1
        by_key.setdefault((s["set"], s["num"]), s)
        if card.get("layout") not in NOT_CARDS:
            real_names.add(s["name"])
        if s["digital"]:
            if card.get("layout") not in NOT_CARDS:
                digital_names.add(s["name"])
            continue
        by_name_all.setdefault(s["name"], []).append(s)
        prev = by_name.get(s["name"])
        if prev is None:
            by_name[s["name"]] = s
        else:
            try:
                if s["usd"] and float(s["usd"]) < float(prev["usd"] or 1e9):
                    by_name[s["name"]] = s
            except (TypeError, ValueError):
                pass

    for lst in by_name_all.values():
        lst.sort(key=lambda s: (0 if s["img_small"] else 1,
                                _to_float(s["usd"], 9999.0)))

    build_index.digital_names = digital_names
    build_index.real_names = real_names
    print(f"  indexed {total:,} printings")
    return by_key, by_name, by_name_all


NOT_CARDS = {"token", "double_faced_token", "emblem", "art_series", "vanguard", "scheme", "planar", "augment", "host"}
CARD_INDEX = "cardindex.json"


def write_card_index(path, by_name):
    """cardindex.json for the "Do I own this?" checker: every card name with its cheapest paper
    price, so cards you don't own can be priced, plus the names that only exist digitally
    (Arena / MTGO), which the checker sets aside. {"p": {name: [cents or null, SET, num]}, "d": [names]}"""
    paper = {}
    for name, c in by_name.items():
        if name not in getattr(build_index, "real_names", (name,)):
            continue
        try:
            cents = int(round(float(c.get("usd")) * 100))
        except (TypeError, ValueError):
            cents = None
        paper[name] = [cents, c.get("set") or "", c.get("num") or ""]
    digital = sorted(n for n in getattr(build_index, "digital_names", ()) if n not in paper)
    data = json.dumps({"p": paper, "d": digital}, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    _atomic_write(path, data)
    print(f"  {CARD_INDEX}: {len(paper):,} paper cards, {len(digital):,} digital-only ({len(data) / 1e6:.1f} MB)")


BASIC_NAMES = ("Plains", "Island", "Swamp", "Mountain", "Forest", "Wastes")


def basic_land_art(by_name_all):
    """Picture for each basic land in the deck builder: a full-art printing that comes in foil,
    from the most recently released set (main expansions preferred over promos and Secret Lairs)."""
    out = {}
    for name in BASIC_NAMES:
        cands = [p for p in by_name_all.get(name, [])
                 if p.get("fa") and p.get("img_normal") and "foil" in (p.get("fin") or [])]
        if not cands:
            cands = [p for p in by_name_all.get(name, []) if p.get("img_normal")]
        pref = [p for p in cands if p.get("st") in ("expansion", "core")] or cands
        if pref:
            best = max(pref, key=lambda p: (p.get("rel") or "", _num_sort_key(str(p.get("num") or ""))))
            out[name] = {"i": best["img_normal"], "th": best.get("img_small") or best["img_normal"],
                         "s": best["set"], "cn": best["num"]}
    return out


def _to_float(v, default):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


# ----------------------------------------------------------------------------
# Matching a card record to a Scryfall printing
# ----------------------------------------------------------------------------

def split_multi(value):
    if value is None:
        return []
    return [p.strip() for p in str(value).split(",") if p.strip()]


def normalise_num(num):
    num = str(num).strip()
    m = re.match(r"^0*(\d+)(.*)$", num)
    return (m.group(1) + m.group(2)) if m else num


BACKGROUND_FILE = "catalog_background.jpg"


def background_layer():
    """Page background: catalog_background.jpg next to this script, embedded so the page stays one file.
    Without the file the page falls back to the plain dark background."""
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), BACKGROUND_FILE)
    if not os.path.exists(path):
        return ""
    with open(path, "rb") as f:
        data = base64.b64encode(f.read()).decode("ascii")
    return f'url("data:image/jpeg;base64,{data}") center 15% / cover no-repeat fixed,'


def resolve(name, set_field, num_field, by_key, by_name, by_name_all):
    """Best-effort match: exact set+number first, then set-matching printing,
    then the cheapest known printing of that name."""
    sets = split_multi(set_field)
    nums = split_multi(num_field)
    name = (name or "").strip()

    for s in sets:
        for n in nums or [""]:
            for candidate in (str(n).strip(), normalise_num(n)):
                hit = by_key.get((s.upper(), candidate))
                if hit:
                    return hit

    printings = by_name_all.get(name) or by_name_all.get(name.split(" // ")[0])
    if printings:
        for s in sets:
            for p in printings:
                if p["set"] == s.upper():
                    return p
        return printings[0]

    return by_name.get(name) or by_name.get(name.split(" // ")[0]) or {}


def to_card_json(name, card, qty, **kw):
    j = _card_json(name, card, qty, **kw)
    if card.get("back"):
        j["bk"] = 1          # has a back side to show in the close-up
    return j


def _card_json(name, card, qty, extra_type="", extra_color="", extra_rarity="", price_override=None):
    legal = card.get("legal") or {}
    usd = None
    if card.get("usd"):
        try:
            usd = round(float(card["usd"]), 2)
        except (TypeError, ValueError):
            usd = None
    return {
        "n": name,
        "s": card.get("set") or "",
        "cn": card.get("num") or "",
        "q": qty,
        "c": extra_color or "",
        "m": card.get("mana") or "",
        "t": card.get("type") or extra_type or "",
        "r": (card.get("rarity") or extra_rarity or "").title() or "\u2014",
        "std": legal.get("standard") == "legal",
        "mod": legal.get("modern") == "legal",
        "cmd": legal.get("commander") == "legal",
        "ci": card.get("ci") or "",
        "p": usd,
        "o": card.get("oracle") or "",
        "i": card.get("img_normal") or "",
        "th": card.get("img_small") or card.get("img_normal") or "",
        "mv": _mana_value(card.get("cmc")),
    }


def _mana_value(cmc):
    """Scryfall's mana value as a whole number (None when unknown, e.g. an unmatched row)."""
    try:
        v = float(cmc)
    except (TypeError, ValueError):
        return None
    return int(v) if v == int(v) else v


# ----------------------------------------------------------------------------
# Collection sheet
# ----------------------------------------------------------------------------

def load_collection(wb, sheet="Collection"):
    if sheet not in wb.sheetnames:
        sys.exit(f"No sheet named {sheet!r} in the workbook. Found: {wb.sheetnames}")
    rows = list(wb[sheet].iter_rows(values_only=True))
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    out = []
    for raw in rows[1:]:
        if not any(v is not None for v in raw):
            continue
        rec = dict(zip(header, raw))
        if rec.get("Card"):
            out.append(rec)
    return out


COLOR_ORDER = ["White", "Blue", "Black", "Red", "Green",
               "Multicolor", "Multicolor Hybrid", "Colorless"]


# Physical box sections, in the order of the Physical filter. Lands and colorless
# cards are kept apart from the sets in the box, so they only appear under
# "Lands" / "Colorless", and casual-only (non-Modern) cards only under "Casual". Modern-legal TLE cards file with TLA, and SOA / SOC cards file with SOS. Every other card appears under each of its listed sets
# that has its own section (Banishing Light, FDN + EOE, shows under both), and
# under "Other" when none of its sets does.
PHYS_SECTIONS = ["TRK", "FRA", "HOB", "MSH", "TMT", "SPM", "ECL", "TLA", "EOE", "SOS", "FIN", "FDN"]
# a set's companion / Commander / bonus cards file with the main set (TRC with Star Trek, FIC with FIN, MSC with MSH...)
from putaway import SECTION_ALIAS as SET_ALIAS, storage_spot, build_putaway


def physical_sections(rec):
    # (no Casual section any more, Dec 21 2026: casual-only cards file like the rest)
    if "Land" in str(rec.get("Type") or ""):
        return ["Lands"]
    if str(rec.get("Color") or "") == "Colorless":
        return ["Colorless"]
    casual = str(rec.get("Legality") or "").strip().lower() == "casual"
    # TLE cards that are Modern/Standard legal live with their main set, TLA
    sets = []
    for s in split_multi(rec.get("Set")):
        s = SET_ALIAS.get(s.upper(), s.upper())
        if s not in sets:
            sets.append(s)
    found = [s for s in sets if s in PHYS_SECTIONS]
    # printings from non-category sets fold into FDN if FDN is listed, else count as Other
    if found and "FDN" not in found and any(x not in PHYS_SECTIONS for x in sets):
        found.append("Other")
    if casual:
        # casual-only cards file in their set's section when the set has one, else in Casual
        return [x for x in found if x != "Other"] or ["Other"]
    return found or ["Other"]


def build_collection_records(collection, by_key, by_name, by_name_all, order=None):
    records, unmatched = [], []
    foils = foil_printings(collection)
    for rec in collection:
        card = resolve(rec.get("Card"), rec.get("Set"), rec.get("Collector #"),
                       by_key, by_name, by_name_all)
        if not card:
            unmatched.append(str(rec.get("Card")))

        try:
            qty = int(rec.get("Qty"))
        except (TypeError, ValueError):
            qty = 1

        j = to_card_json(str(rec.get("Card") or "").strip(), card, qty,
                         extra_type=str(rec.get("Type") or ""),
                         extra_color=str(rec.get("Color") or "Colorless"),
                         extra_rarity=str(rec.get("Rarity") or ""))
        if not j["s"]:
            j["s"] = str(rec.get("Set") or "")
        j["ph"] = physical_sections(rec)
        if order:
            j["bx"] = storage_spot(rec, order)   # the exact box / drawer spot (Put away tab, deck pull lists)
        if not j["cn"]:
            j["cn"] = str(rec.get("Collector #") or "")
        # every printing in this row, e.g. a merged "CMM, FDN" / "32, 497" row -> [["CMM","32"],["FDN","497"]]
        ss = [x.strip().upper() for x in split_multi(rec.get("Set"))]
        ns = [x.strip() for x in str(rec.get("Collector #") or "").split(",") if x.strip()]
        if len(ss) > 1 or len(ns) > 1:
            j["pr"] = [[ss[i] if i < len(ss) else (ss[0] if ss else ""), n] for i, n in enumerate(ns)]
        if not j["m"]:
            j["m"] = str(rec.get("Mana") or "")
        fo = sum(foils.get((x.upper(), normalise_num(n)), 0) or 0
                 for x in (split_multi(rec.get("Set")) or [""])
                 for n in (str(rec.get("Collector #") or "").split(",")) if n.strip())
        if fo:
            j["fo"] = min(fo, qty)
        records.append(j)

    # printing keys ("fra 277") so a search for one printing also finds the other printings of that card
    keys = {}
    for rec in collection:
        for s in split_multi(rec.get("Set")):
            for n in str(rec.get("Collector #") or "").split(","):
                keys.setdefault(str(rec.get("Card") or "").strip(), set()).add(
                    f"{s.strip().lower()} {n.strip().lstrip('0').lower()}")
    for r in records:
        ks = keys.get(r["n"], set())
        if len(ks) > 1:
            r["sk"] = sorted(ks)
    records.sort(key=lambda r: (COLOR_ORDER.index(r["c"]) if r["c"] in COLOR_ORDER else 99,
                                r["n"].lower()))
    return records, unmatched


# ----------------------------------------------------------------------------
# Deck sheets - two shapes, detected generically
# ----------------------------------------------------------------------------

TYPE_BUCKETS = [
    ("Land", "Lands"), ("Creature", "Creatures"), ("Planeswalker", "Planeswalkers"),
    ("Instant", "Instants"), ("Sorcery", "Sorceries"), ("Artifact", "Artifacts"),
    ("Enchantment", "Enchantments"),
]


def bucket_from_type(type_text):
    t = str(type_text or "")
    for needle, label in TYPE_BUCKETS:
        if needle in t:
            return label
    return "Other"


def parse_title_block_decks(ws):
    """Sheets like 'Yuna Bant' / 'Elves Modern': one or more decks, each its
    own title row, blurb row, then a 'Section | Qty | Card | Set | Notes'
    header with an optional sideboard in columns G-J, ending at MAIN TOTAL."""
    decks = []
    rows = list(ws.iter_rows(values_only=True))
    for i, row in enumerate(rows):
        if row[0] == "Section" and row[1] == "Qty" and row[2] == "Card":
            title = rows[i - 2][0] if i >= 2 and isinstance(rows[i - 2][0], str) else ws.title
            blurb = rows[i - 1][0] if i >= 1 and isinstance(rows[i - 1][0], str) else ""
            main, side = [], []
            for r in rows[i + 1:]:
                if r[0] == "MAIN TOTAL":
                    break
                if isinstance(r[1], int) and r[2]:
                    main.append({"section": r[0] or "Other", "qty": r[1], "name": r[2],
                                "set": r[3], "notes": r[4] or ""})
                if len(r) > 8 and isinstance(r[6], int) and r[7]:
                    side.append({"qty": r[6], "name": r[7], "set": r[8] if len(r) > 8 else "",
                                "notes": r[9] if len(r) > 9 else ""})
            decks.append({"name": str(title), "blurb": str(blurb or ""), "sheet": ws.title,
                         "info": {}, "main": main, "side": side})
    return decks


def parse_simple_list_deck(ws):
    """Sheets like 'Primo Zimone' / 'Yuna Commander': a single flat decklist
    starting at row 1, with a 'Deck Info' label/value panel off to the side."""
    rows = list(ws.iter_rows(values_only=True))
    header = rows[0]

    def find(label):
        for idx, v in enumerate(header):
            if v == label:
                return idx
        return None

    cat_col = find("Category")
    type_col = find("Type")
    num_col = find("Collector #")
    info_col = find("Deck Info")
    pulled_col = find("Pulled from")

    info = {}
    if info_col is not None:
        for r in rows[1:]:
            label = r[info_col] if info_col < len(r) else None
            value = r[info_col + 1] if info_col + 1 < len(r) else None
            if label:
                info[str(label)] = value

    main, side = [], []
    target = main
    for r in rows[1:]:
        qty, name, set_ = r[0], r[1], r[2] if len(r) > 2 else None
        # a "SIDEBOARD" row in column A: the rows under it are swap-ins kept with the deck, outside the 100
        if str(qty or "").strip().lower() == "sideboard":
            target = side
            continue
        if not (isinstance(qty, int) and name):
            continue
        if cat_col is not None and cat_col < len(r) and r[cat_col]:
            section = r[cat_col]
        elif type_col is not None and type_col < len(r):
            section = bucket_from_type(r[type_col])
        else:
            section = "Other"
        num = r[num_col] if num_col is not None and num_col < len(r) else None
        pulled = r[pulled_col] if pulled_col is not None and pulled_col < len(r) else None
        # a sideboard card's 'Pulled from' can end "· Swap for: <main-deck card>"
        parts = [x.strip() for x in str(pulled or "").split(" \u00b7 ")]
        swap = next((x.split(":", 1)[1].strip() for x in parts if x.lower().startswith("swap for:")), "")
        pulled = " \u00b7 ".join(x for x in parts if x and not x.lower().startswith("swap for:"))
        target.append({"section": section, "qty": qty, "name": name, "set": set_, "num": num,
                       "notes": f"Swap for {swap}" if swap else "", "pulled": pulled})

    name = info.get("Name") or ws.title
    blurb = info.get("Strategy") or info.get("Commander text") or ""
    return [{"name": str(name), "blurb": str(blurb or ""), "sheet": ws.title,
             "info": {k: v for k, v in info.items() if v is not None}, "main": main, "side": side}]


def parse_decks(wb):
    decks = []
    for name in wb.sheetnames:
        if name.strip().lower() in SKIP_SHEETS:
            continue
        ws = wb[name]
        rows = list(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        header = rows[0] if rows else ()
        if header[:1] == ("Qty",) and len(header) > 1 and header[1] == "Card":
            decks.extend(parse_simple_list_deck(ws))
        else:
            found = parse_title_block_decks(ws)
            if found:
                decks.extend(found)
    return decks


def enrich_decks(decks, by_key, by_name, by_name_all):
    for deck in decks:
        for side_key in ("main", "side"):
            enriched = []
            for entry in deck[side_key]:
                card = resolve(entry["name"], entry.get("set"), entry.get("num"), by_key, by_name, by_name_all)
                j = to_card_json(str(entry["name"]).strip(), card, entry["qty"])
                if not j["s"] and entry.get("set"):
                    j["s"] = str(entry["set"])
                if not j["cn"] and entry.get("num"):
                    j["cn"] = str(entry["num"])
                j["section"] = entry.get("section", "")
                if entry.get("pulled"):
                    j["pulled"] = entry["pulled"]
                if not entry.get("set") or str(entry.get("set")).strip().upper() == "BASIC":
                    j["noset"] = 1
                j["notes"] = entry.get("notes", "")
                enriched.append(j)
            deck[side_key] = enriched
    return decks


# ----------------------------------------------------------------------------
# Chocobo Binder tab (optional sheet)
# ----------------------------------------------------------------------------

BINDER_SHEET = "Chocobo Binder"


def deck_updates(decks, xlsx_path):
    """When each deck tab last changed, from the commit history of the workbook (commit messages
    name the deck, e.g. "Arahbo Commander: swap ..."). Decks the history never names get no date."""
    import subprocess
    from datetime import datetime, timezone
    try:
        out = subprocess.run(["git", "log", "--format=%cI%x09%s", "--", os.path.basename(xlsx_path)],
                             cwd=os.path.dirname(os.path.abspath(xlsx_path)) or ".",
                             capture_output=True, text=True, timeout=30).stdout
    except Exception:
        return
    log = []
    for line in out.splitlines():
        when, _, subject = line.partition("\t")
        try:
            # only the part before the colon names the deck ("Arahbo Commander: swap ...")
            log.append((datetime.fromisoformat(when).astimezone(timezone.utc), subject.split(":")[0].lower()))
        except ValueError:
            continue
    for d in decks:
        names = {str(d.get("sheet") or "").lower(), deck_label(d.get("sheet") or "").lower()}
        names.discard("")
        hit = next((w for w, subj in log if any(n in subj for n in names)), None)   # newest first
        if hit:
            d["upd"] = hit.strftime("%Y-%m-%dT%H:%M:%SZ")


def deck_label(sheet):
    """Short deck name for the binder overlay: 'Jodah Commander' -> 'Jodah'."""
    s = str(sheet or "").strip()
    for tail in (" Commander",):
        if s.endswith(tail) and len(s) > len(tail):
            s = s[: -len(tail)]
    return s


def is_precon(deck):
    """A deck tab made from a bought precon: its Deck Info 'Source' starts 'Purchased precon'."""
    return str((deck.get("info") or {}).get("Source") or "").strip().lower().startswith("purchased precon")


def is_formed(deck):
    """A deck that's physically put together from your own cards (its cards are out of the
    binder): its Deck Info 'Source' starts 'Built from owned cards' - Jodah and Najeela today.
    Precons hold their own copies, and list-only tabs (Elves, Yuna Bant) aren't built,
    so neither claims binder cards."""
    return str((deck.get("info") or {}).get("Source") or "").strip().lower().startswith("built from owned cards")


def deck_index(decks):
    """{front-face name, lowercased: {deck label: copies}} for every card in a physically built deck."""
    idx = {}
    precons = {str(d.get("sheet") or "").lower() for d in decks or [] if is_precon(d)}
    for d in decks or []:
        if is_precon(d) or not is_formed(d):
            continue
        label = deck_label(d.get("sheet") or d.get("name"))
        for part in ("main", "side"):
            # a sideboard copy is set aside with the deck: the binder band reads "Side: Arahbo"
            plabel = label if part == "main" else f"Side: {label}"
            for c in d.get(part) or []:
                # a copy taken from the boxes or from a precon doesn't empty a binder pocket
                pf = str(c.get("pulled") or "").split(" \u00b7 ")[0].strip().lower()
                if pf and (pf.startswith("boxes") or pf.startswith("loose") or pf in precons):
                    continue
                key = str(c.get("n") or c.get("name") or "").split(" // ")[0].strip().lower()
                if not key:
                    continue
                try:
                    q = int(c.get("q") or c.get("qty") or 1)
                except (TypeError, ValueError):
                    q = 1
                per = idx.setdefault(key, {})
                per[plabel] = per.get(plabel, 0) + q
    return idx


def box_copies_in_decks(decks):
    """{front name: [(deck label, SET, number, copies)]} for built-deck copies marked as pulled from the boxes.
    Such a card may have been given a binder pocket later (Professional Face-Breaker): see load_binder."""
    out = {}
    for d in decks or []:
        if is_precon(d) or not is_formed(d):
            continue
        label = deck_label(d.get("sheet") or d.get("name"))
        for part in ("main", "side"):
            for c in d.get(part) or []:
                pf = str(c.get("pulled") or "").split(" \u00b7 ")[0].strip().lower()
                if not pf.startswith(("boxes", "loose")):
                    continue
                key = str(c.get("n") or c.get("name") or "").split(" // ")[0].strip().lower()
                try:
                    q = int(c.get("q") or c.get("qty") or 1)
                except (TypeError, ValueError):
                    q = 1
                out.setdefault(key, []).append((label if part == "main" else f"Side: {label}",
                                                str(c.get("s") or "").upper(), normalise_num(str(c.get("cn") or "")), q))
    return out


def owned_by_name(collection):
    """{front-face name, lowercased: copies owned} from the Collection sheet."""
    out = {}
    for rec in collection or []:
        key = str(rec.get("Card") or "").split(" // ")[0].strip().lower()
        try:
            q = int(rec.get("Qty"))
        except (TypeError, ValueError):
            q = 1
        if key:
            out[key] = out.get(key, 0) + q
    return out


FOIL_RE = re.compile(r"Foil:\s*([A-Za-z0-9]+)\s+([0-9A-Za-z]+)(?:\s*x(\d+))?", re.I)


def foil_printings(collection):
    """{(SET, num): foil copies or None for 'every copy'} from the Collection Notes column,
    written as 'Foil: FRA 368' (all copies) or 'Foil: FRA 220 x1' (just that many)."""
    out = {}
    for rec in collection or []:
        try:
            qty = int(rec.get("Qty"))
        except (TypeError, ValueError):
            qty = 1
        # 'every copy' means the row's quantity when the row is one printing; a merged
        # row's split between printings isn't recorded, so count one unless 'xN' says more
        single = len(split_multi(rec.get("Collector #"))) <= 1
        for m in FOIL_RE.finditer(str(rec.get("Notes") or "")):
            n = int(m.group(3)) if m.group(3) else (qty if single else 1)
            k = (m.group(1).upper(), normalise_num(m.group(2)))
            out[k] = out.get(k, 0) + n
    return out


# ----------------------------------------------------------------------------
# Want List tab (optional sheet): cards you're hunting for, with a target price
# ----------------------------------------------------------------------------

WANT_SHEET = "Want List"
WANT_HEADERS = ["Card", "Set", "Collector #", "Foil", "Target price", "Notes", "Added"]


def cheapest_playable(name, by_name, by_name_all):
    """Cheapest paper printing, skipping gold-bordered / oversized / collector-only ones."""
    for n in (name, name.split(" // ")[0]):
        real = [c for c in by_name_all.get(n, []) if not c.get("np")]
        priced = [c for c in real if _to_float(c.get("usd"), 0) > 0]
        if priced:
            return min(priced, key=lambda c: float(c["usd"]))
        if real:
            return real[0]
    return by_name.get(name) or by_name.get(name.split(" // ")[0]) or {}


def load_wants(wb, by_key, by_name, by_name_all, collection=None):
    """Rows of the 'Want List' sheet (Card | Set | Collector # | Foil | Target price | Notes | Added).
    Set / number are optional: without them the cheapest paper printing is tracked."""
    if WANT_SHEET not in wb.sheetnames:
        return []
    rows = list(wb[WANT_SHEET].iter_rows(values_only=True))
    if not rows:
        return []
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    ix = {h: i for i, h in enumerate(header)}
    get = lambda r, h: r[ix[h]] if h in ix and ix[h] < len(r) else None
    owned = {}                     # front name -> printings already owned, for "you just want the pretty one"
    for rec in collection or []:
        key = str(rec.get("Card") or "").split(" // ")[0].strip().lower()
        if key:
            owned.setdefault(key, []).append(f"{rec.get('Set') or ''} {rec.get('Collector #') or ''}".strip())
    out = []
    for r in rows[1:]:
        name = str(get(r, "Card") or "").strip()
        if not name:
            continue
        set_, num = get(r, "Set"), get(r, "Collector #")
        if set_ or num:
            card = resolve(name, set_, num, by_key, by_name, by_name_all)
        else:
            card = cheapest_playable(name, by_name, by_name_all)
        foil = str(get(r, "Foil") or "").strip().lower() in ("y", "yes", "true", "1", "foil")
        j = to_card_json(card.get("name") or name, card, 0)
        price = card.get("usd_foil") if foil else card.get("usd")
        try:
            j["p"] = round(float(price), 2)
        except (TypeError, ValueError):
            j["p"] = None
        try:
            j["tg"] = round(float(get(r, "Target price")), 2)
        except (TypeError, ValueError):
            j["tg"] = None
        j["fo"] = 1 if foil else 0
        j["nt"] = str(get(r, "Notes") or "")
        added = get(r, "Added")
        j["ad"] = added.strftime("%Y-%m-%d") if hasattr(added, "strftime") else str(added or "")
        j["key"] = f"{j['s']} {j['cn']}" if j["s"] and j["cn"] else ""
        j["ow"] = owned.get(name.split(" // ")[0].strip().lower(), [])
        j["fm"] = "foil" if foil else "usd"
        out.append(j)
    print(f"  want list: {len(out)} card(s)")
    return out


PENDING_SHEET = "Pending"
PENDING_COLUMNS = ["Batch", "Color", "Mana", "Rarity", "Card", "Set", "Qty", "Legality", "Notes", "Collector #", "Type", "Added"]


def load_proposals(xlsx_path, by_key, by_name, by_name_all):
    """proposals.json next to the workbook: suggested printing swaps shown on What's new with
    pictures, for the owner to look over before anything changes. Empty when there's none."""
    path = os.path.join(os.path.dirname(os.path.abspath(xlsx_path)), "proposals.json")
    if not os.path.exists(path):
        return None
    try:
        with open(path, encoding="utf-8") as f:
            prop = json.load(f)
    except (OSError, ValueError):
        return None
    for g in prop.get("groups", []):
        for it in g.get("items", []):
            for o in [it.get("current")] + list(it.get("options") or []):
                if not o:
                    continue
                card = resolve(it["card"], o.get("s"), o.get("cn"), by_key, by_name, by_name_all) or {}
                o["i"] = card.get("img_normal") or ""
                o["p"] = card.get("usd")
    return prop


def load_pending(wb, by_key, by_name, by_name_all):
    """Cards waiting for the owner to check them on the What's new tab before they go into
    Collection (batches of more than 10 cards). Sheet 'Pending': one row per card, grouped by Batch.
    Each card carries up to 16 other printings of the same name so a wrong printing can be swapped."""
    if PENDING_SHEET not in wb.sheetnames:
        return []
    rows = list(wb[PENDING_SHEET].iter_rows(values_only=True))
    if len(rows) < 2:
        return []
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    ix = {h: i for i, h in enumerate(header)}
    get = lambda r, h: r[ix[h]] if h in ix and ix[h] < len(r) else None
    batches = {}
    for r in rows[1:]:
        name = str(get(r, "Card") or "").strip()
        if not name:
            continue
        batch = str(get(r, "Batch") or "New cards").strip()
        set_, num = str(get(r, "Set") or "").strip(), str(get(r, "Collector #") or "").strip()
        card = resolve(name, set_, num, by_key, by_name, by_name_all)
        try:
            qty = int(get(r, "Qty") or 1)
        except (TypeError, ValueError):
            qty = 1
        j = to_card_json(name, card, qty, extra_color=str(get(r, "Color") or ""),
                         extra_rarity=str(get(r, "Rarity") or ""))
        # keep the set / number the owner gave, even if Scryfall has no exact match
        j["s"], j["cn"] = set_ or j["s"], num or j["cn"]
        notes = str(get(r, "Notes") or "")
        j["nt"] = notes
        j["fo"] = 1 if "foil" in notes.lower() else 0
        j["rl"] = str(get(r, "Rarity") or "")
        alts = []
        for p in by_name_all.get(card.get("name") or name, [])[:40]:
            if (p["set"], p["num"]) == (j["s"], j["cn"]):
                continue
            alts.append([p["set"], p["num"], p.get("img_small") or "", p.get("img_normal") or "", (p.get("rarity") or "")[:1].upper()])
            if len(alts) >= 16:
                break
        j["alt"] = alts
        b = batches.setdefault(batch, {"b": batch, "ad": "", "cards": []})
        added = get(r, "Added")
        if added and not b["ad"]:
            b["ad"] = added.strftime("%Y-%m-%d") if hasattr(added, "strftime") else str(added)
        b["cards"].append(j)
    out = list(batches.values())
    print(f"  pending: {sum(len(b['cards']) for b in out)} card(s) in {len(out)} batch(es)")
    return out


def load_binder(wb, by_key, by_name, by_name_all, decks=None, collection=None):
    """Reads the 'Chocobo Binder' sheet (Section | Color | Card | Set | Collector # |
    Rarity | Qty | Price (USD ea) | ... | Slots) and lays it out as pages of nine
    pockets. Rows whose Card starts with '--' are spare pockets. Returns None when
    the workbook has no such sheet."""
    if BINDER_SHEET not in wb.sheetnames:
        return None
    rows = list(wb[BINDER_SHEET].iter_rows(min_row=1, max_col=12, values_only=True))
    if not rows:
        return None
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    need = ["Section", "Color", "Card", "Set", "Collector #", "Rarity", "Qty", "Price (USD ea)", "Slots"]
    if any(n not in header for n in need):
        print(f"  '{BINDER_SHEET}' sheet is missing columns; skipping the binder tab")
        return None
    ix = {h: i for i, h in enumerate(header)}
    in_decks = deck_index(decks)
    owned_names = owned_by_name(collection)
    box_decks, owned_print = box_copies_in_decks(decks), owned_by_printing(collection)
    foils = foil_printings(collection)

    cards, cidx, slots = [], {}, {}
    for r in rows[1:]:
        name = r[ix["Card"]]
        slot_text = str(r[ix["Slots"]] if r[ix["Slots"]] is not None else "").strip()
        m = re.match(r"^(\d+)(?:\s*-\s*(\d+))?$", slot_text)
        if not name or not m:
            continue
        first, last = int(m.group(1)), int(m.group(2) or m.group(1))
        name = str(name).strip()
        if name.startswith("--"):
            idx, label = -1, ""
        else:
            set_field, num_field = r[ix["Set"]], r[ix["Collector #"]]
            key = (name, str(set_field), str(num_field))
            if key not in cidx:
                card = resolve(name, set_field, num_field, by_key, by_name, by_name_all)
                try:
                    qty = int(r[ix["Qty"]])
                except (TypeError, ValueError):
                    qty = 1
                j = to_card_json(name, card, qty,
                                 extra_color=str(r[ix["Color"]] or "Colorless"),
                                 extra_rarity=str(r[ix["Rarity"]] or ""))
                try:
                    j["p"] = round(float(r[ix["Price (USD ea)"]]), 2)
                except (TypeError, ValueError):
                    pass
                if not j["s"]:
                    j["s"] = str(set_field or "").split(",")[0].strip()
                if not j["cn"]:
                    j["cn"] = str(num_field or "")
                # foil copies in this pocket (shown with a foil shine)
                sets_, nums_ = split_multi(set_field), split_multi(num_field)
                pairs = list(zip(sets_, nums_)) if len(sets_) == len(nums_) else [(sets_[0] if sets_ else "", n) for n in nums_]
                fo = 0
                for s_, n_ in pairs:
                    k_ = (s_.upper(), normalise_num(n_))
                    if k_ in foils:
                        fo += foils[k_]
                if fo:
                    j["fo"] = min(fo, qty)
                front = name.split(" // ")[0].strip().lower()
                dk = dict(in_decks.get(front) or {})
                # the deck's copy came from the boxes, but every copy of that printing belongs to this pocket now
                for lb, s_, n_, q_ in box_decks.get(front, []):
                    have = owned_print.get((s_, n_), 0)
                    if have and (s_, n_) in [(a.upper(), normalise_num(b)) for a, b in pairs] and have <= qty:
                        dk[lb] = dk.get(lb, 0) + q_
                if dk:
                    j["dk"] = list(dk)    # deck tabs this card is listed in
                    # in two or more built decks but this pocket has too few copies for each: they share
                    # (copies in a sealed precon don't count: Counterspell DSC 114 sits in Jump Scare)
                    if len(dk) > 1 and qty < sum(dk.values()):
                        j["sh"] = 1
                    # copies that stay in the pocket while the decks are together
                    if qty > sum(dk.values()):
                        j["st"] = qty - sum(dk.values())
                cidx[key] = len(cards)
                cards.append(j)
            idx = cidx[key]
            # page labels: color group + rarity block, e.g. "Red mythics", "Red rares", "Red U/C"
            label = f'{r[ix["Section"]]} ' + {"M": "mythics", "R": "rares"}.get(str(r[ix["Rarity"]] or "").strip(), "U/C")
        for s in range(first, last + 1):
            slots[s] = (idx, label)

    if not slots:
        return None
    n_pages = (max(slots) + 8) // 9
    pages = []
    for pg in range(1, n_pages + 1):
        picks = [slots.get((pg - 1) * 9 + k + 1, (-1, "")) for k in range(9)]
        labels = []
        for idx, label in picks:
            if idx >= 0 and (not labels or labels[-1] != label):
                labels.append(label)
        pages.append({"pg": pg, "l": labels, "s": [p[0] for p in picks]})

    value = sum((cards[i]["p"] or 0) * cards[i]["q"] for pg in pages for i in pg["s"] if i >= 0)
    print(f"  binder: {n_pages} pages, {sum(1 for p in pages for i in p['s'] if i >= 0)} pockets "
          f"holding {sum(cards[i]['q'] for p in pages for i in p['s'] if i >= 0)} cards")
    return {"name": BINDER_SHEET, "value": round(value, 2), "cards": cards, "pages": pages}



# ----------------------------------------------------------------------------
# Reference files: lookup CSV + trimmed oracle / prices JSON
# ----------------------------------------------------------------------------

LEGAL_FORMATS = ("standard", "pioneer", "modern", "legacy", "commander", "historic")


def _face_mana(card):
    mana = card.get("mana_cost")
    if not mana and card.get("card_faces"):
        mana = " // ".join(f.get("mana_cost", "") for f in card["card_faces"]).strip(" /")
    return mana or ""


def _stats(obj, into):
    if obj.get("power") is not None or obj.get("toughness") is not None:
        into["pt"] = f"{obj.get('power', '')}/{obj.get('toughness', '')}"
    for field in ("loyalty", "defense"):
        if obj.get(field) is not None:
            into[field] = obj[field]
    return into


def oracle_trim(card):
    """The rules-relevant fields of one printing, compact enough to attach."""
    faces = card.get("card_faces") or []
    legal = card.get("legalities") or {}
    out = {
        "name": card.get("name", ""),
        "set": str(card.get("set", "")).upper(),
        "num": str(card.get("collector_number", "")),
        "mana": _face_mana(card),
        "cmc": card.get("cmc"),
        "type": card.get("type_line", ""),
        "ci": "".join(sorted(card.get("color_identity") or [])),
        "oracle": card.get("oracle_text") or "",
        "keywords": card.get("keywords") or [],
        "legal": [f for f in LEGAL_FORMATS if legal.get(f) in ("legal", "restricted")],
    }
    art = card.get("illustration_id") or (faces[0].get("illustration_id") if faces else None)
    if art:
        out["art"] = art                # same artwork = same illustration_id (used to clear the Want List)
    banned = [f for f in LEGAL_FORMATS if legal.get(f) == "banned"]
    if banned:
        out["banned"] = banned
    _stats(card, out)
    if faces:
        out["faces"] = [_stats(f, {
            "name": f.get("name", ""),
            "mana": f.get("mana_cost", ""),
            "type": f.get("type_line", ""),
            "oracle": f.get("oracle_text", ""),
        }) for f in faces]
    if not out["keywords"]:
        del out["keywords"]
    return out


def _num_sort_key(num):
    m = re.match(r"^(\d+)(.*)$", num)
    return (0, int(m.group(1)), m.group(2)) if m else (1, 0, num)


class ReferenceBuilder:
    """Collects the reference files while the card data is read once."""

    def __init__(self, owned, want_json):
        self.owned = owned                # {(SET, num): qty}
        self.want_json = want_json
        self.csv_rows = []
        self.oracle = {}
        self.prices = {}

    def add(self, card):
        set_code = str(card.get("set", "")).upper()
        num = str(card.get("collector_number", ""))
        legal = card.get("legalities") or {}

        if not card.get("digital"):
            self.csv_rows.append([
                set_code, num, card.get("name", ""),
                (card.get("rarity") or " ")[0].upper(),
                "".join(sorted(card.get("color_identity") or [])),
                _face_mana(card),
                card.get("type_line", ""),
                "Y" if legal.get("standard") == "legal" else "N",
                "Y" if legal.get("modern") == "legal" else "N",
                self.owned.get((set_code, num), 0),
            ])

        if not self.want_json or card.get("layout") == "art_series":
            return
        key = f"{set_code} {num}"
        if key in self.oracle:
            return
        trimmed = oracle_trim(card)
        self.oracle[key] = trimmed
        prices = card.get("prices") or {}
        usd, usd_foil = prices.get("usd"), prices.get("usd_foil")
        if not (usd or usd_foil):
            return                      # no USD price: leave it out of the price file
        priced = {"name": trimmed["name"], "rarity": card.get("rarity", "")}
        if usd:
            priced["usd"] = usd
        if usd_foil:
            priced["usd_foil"] = usd_foil
        if card.get("promo"):
            priced["promo"] = True
        if card.get("digital"):
            priced["digital"] = True
        self.prices[key] = priced

    # -- writing -----------------------------------------------------------

    def write_csv(self, path):
        self.csv_rows.sort(key=lambda r: (r[0], _num_sort_key(r[1])))
        buf = io.StringIO()
        w = csv.writer(buf, lineterminator="\r\n")
        w.writerow(["set", "num", "name", "rarity", "ci", "mana", "type", "std", "mod", "owned"])
        w.writerows(self.csv_rows)
        data = buf.getvalue().encode("utf-8")
        if os.path.exists(path):
            with open(path, "rb") as fh:
                if fh.read() == data:
                    print(f"  {os.path.basename(path)} already up to date")
                    return False
        _atomic_write(path, data)
        print(f"  wrote {os.path.basename(path)} ({len(self.csv_rows):,} rows)")
        return True

    def write_json(self, ref_dir, published):
        about = {
            "source": "Scryfall Default Cards bulk data",
            "published": published,
            "built": datetime.now(timezone.utc).strftime("%Y-%m-%d"),
            "key": 'set code + space + collector number, e.g. "FIN 123"',
        }
        for name, cards, note in (
            (ORACLE_JSON, self.oracle, "faces holds each side of double-faced / split cards"),
            (PRICES_JSON, self.prices,
             "USD prices only, same keys as scryfall_oracle_trimmed.json; TCGplayer market "
             "snapshot. Printings with no USD price are left out; promo / digital appear only when true"),
        ):
            doc = {"about": dict(about, note=note, count=len(cards)), "cards": cards}
            data = json.dumps(doc, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
            _atomic_write(os.path.join(ref_dir, name), data)
            print(f"  wrote {name} ({len(cards):,} printings, {len(data) / 1e6:.0f} MB)")


def _atomic_write(path, data):
    tmp = path + ".part"
    with open(tmp, "wb") as fh:
        fh.write(data)
    os.replace(tmp, path)


def owned_by_printing(collection):
    """{(SET, num): qty} from the Collection sheet. A merged row that lists
    several printings credits its full quantity to each of them."""
    owned = {}
    for rec in collection:
        sets = [s.upper() for s in split_multi(rec.get("Set"))]
        nums = [str(n) for n in split_multi(rec.get("Collector #"))]
        try:
            qty = int(rec.get("Qty"))
        except (TypeError, ValueError):
            qty = 1
        if len(sets) == len(nums):
            pairs = zip(sets, nums)
        elif len(sets) == 1:
            pairs = ((sets[0], n) for n in nums)
        else:
            pairs = ((s, n) for s in sets for n in nums)
        for s, n in pairs:
            for candidate in {n, normalise_num(n)}:
                owned[(s, candidate)] = owned.get((s, candidate), 0) + qty
    return owned


def write_card_images(path, collection, by_key):
    """card_images.json: image links for only the printings in the Collection sheet."""
    cards, missing = {}, []
    for (set_code, num) in sorted(owned_by_printing(collection)):
        hit = by_key.get((set_code, num))
        if not hit:
            continue
        key = f"{set_code} {hit['num']}"
        if key in cards:
            continue
        if hit.get("img_normal"):
            cards[key] = {"name": hit["name"], "normal": hit["img_normal"],
                          "small": hit.get("img_small") or hit["img_normal"]}
        else:
            missing.append(key)
    doc = {"about": {"source": "Scryfall Default Cards bulk data",
                     "note": "Picture links for owned printings only (Collection sheet)",
                     "key": 'set code + space + collector number, e.g. "FIN 123"',
                     "count": len(cards)},
           "cards": cards}
    data = json.dumps(doc, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    if os.path.exists(path):
        with open(path, "rb") as fh:
            old = fh.read()
        try:
            if json.loads(old).get("cards") == cards:
                print(f"  {IMAGES_JSON} already up to date ({len(cards):,} printings)")
                return
        except ValueError:
            pass
    _atomic_write(path, data)
    print(f"  wrote {IMAGES_JSON} ({len(cards):,} printings, {len(data) / 1e3:.0f} KB)"
          + (f"; {len(missing)} have no picture on Scryfall" if missing else ""))


def read_stamp(path):
    try:
        with open(path, encoding="utf-8") as fh:
            return fh.read().strip()
    except OSError:
        return ""


# ----------------------------------------------------------------------------
# HTML
# ----------------------------------------------------------------------------

PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="robots" content="noindex, nofollow, noarchive">
<meta name="theme-color" content="#101418">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
<meta name="apple-mobile-web-app-title" content="MTG Catalog">
<link rel="manifest" href="manifest.webmanifest">
<link rel="icon" type="image/png" href="icon-192.png">
<link rel="apple-touch-icon" href="icon-192.png">
<title>Card catalog</title>
<style>
  :root {
    --ink:        #101418;
    --ink-raised: #171d24;
    --ink-line:   #242c36;
    --text:       #e7e3da;
    --text-dim:   #8e9099;
    --white:  #f2e3bd;
    --blue:   #7fb6df;
    --black:  #a99fb2;
    --red:    #e08a76;
    --green:  #86bf96;
    --gold:   #dcc271;
    --grey:   #9aa0a8;
  }
  * { box-sizing: border-box; }
  html { scroll-padding-top: 8.5rem; }
  body {
    margin: 0; color: var(--text);
    background: linear-gradient(180deg, rgba(11,14,18,.42) 0, rgba(11,14,18,.80) 55vh, rgba(11,14,18,.90) 100%) fixed,
                __BG__ var(--ink);
    font: 400 15px/1.55 "Iowan Old Style", "Palatino Linotype", Palatino, Georgia, serif;
    -webkit-font-smoothing: antialiased;
  }
  button, select, input { font-family: inherit; }

  header { padding: 2.2rem 1.5rem 0; max-width: 1500px; margin: 0 auto; }
  h1 { margin: 0; font-size: clamp(2rem, 5vw, 3.1rem); font-weight: 400; letter-spacing: -0.02em; }
  .tally { margin: .45rem 0 0; color: var(--text-dim); font-size: .95rem; }
  .tally b { color: var(--text); font-weight: 400; }
  .asof { margin: .15rem 0 1.1rem; color: var(--text-dim); font-size: .8rem; }

  .modes { display: flex; gap: 1.6rem; border-bottom: 1px solid var(--ink-line); }
  .mode {
    background: none; border: none; color: var(--text-dim); cursor: pointer;
    font: inherit; font-size: 1rem; padding: 0 0 .7rem; border-bottom: 2px solid transparent;
  }
  .mode.active { color: var(--text); border-color: var(--gold); }
  .mode:hover { color: var(--text); }

  /* the tab list stays at the top while you scroll; the filter bar sits right under it */
  .modebar { position: sticky; top: 0; z-index: 22; background: rgba(16,20,24,.93); backdrop-filter: blur(8px);
             padding: .55rem 1.5rem 0; }
  .modebar .modes { max-width: 1500px; margin: 0 auto; }
  .controls {
    position: sticky; top: var(--navh, 2.6rem); z-index: 20;
    background: rgba(16,20,24,.93); backdrop-filter: blur(8px);
    border-bottom: 1px solid var(--ink-line); padding: .85rem 1.5rem;
  }
  .controls-inner { max-width: 1500px; margin: 0 auto; display: flex; flex-wrap: wrap; gap: .6rem; align-items: center; }
  input[type=search], input[type=text], select {
    background: var(--ink-raised); border: 1px solid var(--ink-line); color: var(--text);
    border-radius: 3px; padding: .48rem .65rem; font-size: .9rem;
  }
  input[type=search] { flex: 1 1 15rem; min-width: 11rem; }
  input[type=search]::placeholder, input[type=text]::placeholder { color: var(--text-dim); }
  /* an x at the right end of every search box once it has text; tapping it clears the box (script: clearZone) */
  input[type=search]::-webkit-search-cancel-button { -webkit-appearance: none; display: none; }
  input[type=search]:not(:placeholder-shown) {
    padding-right: 2.6rem; background-repeat: no-repeat; background-position: right .8rem center; background-size: 1rem;
    background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'%3E%3Cpath d='M3 3l10 10M13 3L3 13' stroke='%23e8e4d8' stroke-width='2' stroke-linecap='round'/%3E%3C/svg%3E");
  }
  :focus-visible { outline: 2px solid var(--gold); outline-offset: 1px; }

  .pips { display: flex; gap: .3rem; }
  .pip {
    width: 2rem; height: 2rem; border-radius: 50%;
    border: 1px solid var(--ink-line); background: var(--ink-raised); color: var(--text-dim);
    font: 600 .78rem/1 system-ui, sans-serif; display: grid; place-items: center; cursor: pointer;
  }
  .pip[data-c="White"] { color: var(--white); }
  .pip[data-c="Blue"] { color: var(--blue); }
  .pip[data-c="Black"] { color: var(--black); }
  .pip[data-c="Red"] { color: var(--red); }
  .pip[data-c="Green"] { color: var(--green); }
  .pip[data-c="Multicolor"], .pip[data-c="Multicolor Hybrid"] { color: var(--gold); }
  .pip[data-c="Colorless"] { color: var(--grey); }
  .pip[aria-pressed="true"] { background: currentColor; }
  .pip[aria-pressed="true"] span { color: var(--ink); }

  .spacer { flex: 1 1 auto; }
  .reset, .link-btn {
    background: none; border: none; color: var(--text-dim); font-size: .88rem;
    cursor: pointer; text-decoration: underline; text-underline-offset: 3px; padding: .4rem;
  }
  .reset:hover, .link-btn:hover { color: var(--text); }

  .btn {
    background: var(--ink-raised); border: 1px solid var(--ink-line); color: var(--text);
    border-radius: 3px; padding: .48rem .8rem; font-size: .88rem; cursor: pointer;
  }
  .btn:hover { border-color: var(--gold); }
  .btn.primary { border-color: var(--gold); color: var(--gold); }
  .btn.danger:hover { border-color: var(--red); color: var(--red); }

  main { max-width: 1500px; margin: 0 auto; padding: 1.4rem 1.5rem 5rem; }
  .grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(196px, 1fr)); gap: 1.35rem 1.1rem; }
  .grid.small { grid-template-columns: repeat(auto-fill, minmax(148px, 1fr)); gap: 1rem .8rem; }
  .card { position: relative; cursor: pointer; margin: 0; }
  .frame {
    position: relative; aspect-ratio: 488 / 680; border-radius: 4.75% / 3.5%;
    overflow: hidden; background: var(--ink-raised); box-shadow: 0 0 0 1px var(--ink-line);
  }
  .frame img { width: 100%; height: 100%; object-fit: cover; display: block; }
  .noimg { height: 100%; display: grid; place-content: center; padding: 1rem; text-align: center;
           color: var(--text-dim); font-size: .82rem; }
  .fwrap { position: relative; }
  .zoom-btn { position: absolute; top: 12%; right: 4%; z-index: 3; display: inline-flex; align-items: center; gap: .3rem; min-width: 36px; height: 36px;
    justify-content: center; padding: 0 .5rem; border-radius: 18px; border: 1px solid var(--gold); background: rgba(12,15,20,.86); color: var(--gold);
    font: 600 .72rem/1 system-ui, sans-serif; cursor: pointer; }
  .two-sided { cursor: pointer; }
  .turn-btn { display: block; width: 100%; margin-top: .6rem; }
  .card.in-binder .frame { box-shadow: 0 0 0 2px var(--gold), 0 0 14px rgba(220,194,113,.45); }
  .meta .bspot { display: block; color: var(--gold); font-size: .76rem; }
  .qty { position: absolute; top: -.6rem; right: -.6rem; z-index: 2; background: #101418;
         border: 1px solid var(--gold); color: var(--gold); border-radius: 999px; padding: .05rem .45rem;
         font: 700 .76rem/1.4 system-ui, sans-serif; box-shadow: 0 1px 5px rgba(0,0,0,.7); pointer-events: none; }
  .card .nm-top { display: block; font-size: .88rem; line-height: 1.3; margin-bottom: .4rem; padding-right: 1.9rem;
                  white-space: nowrap; overflow: hidden; text-overflow: ellipsis; text-shadow: 0 1px 3px rgba(0,0,0,.8); }
  .meta { margin-top: .45rem; font-size: .84rem; line-height: 1.35; text-shadow: 0 1px 3px rgba(0,0,0,.85); }
  .meta .sub { color: #a9abb3; }
  .meta .nm { display: block; }
  .meta .sub { color: var(--text-dim); font-size: .78rem; }

  .empty { color: var(--text-dim); padding: 4rem 0; text-align: center; }
  .empty b { display: block; color: var(--text); font-size: 1.15rem; margin-bottom: .4rem; }
  #sentinel { height: 1px; }

  dialog { border: 1px solid var(--ink-line); background: var(--ink-raised); color: var(--text);
           border-radius: 6px; padding: 0; max-width: 640px; width: calc(100% - 2rem); }
  dialog::backdrop { background: rgba(8,10,13,.78); }
  .sheet { display: grid; grid-template-columns: 200px 1fr; gap: 1.25rem; padding: 1.25rem; }
  .sheet img { width: 100%; border-radius: 4.75% / 3.5%; }
  .sheet h2 { margin: 0 0 .15rem; font-size: 1.3rem; font-weight: 400; }
  .sheet .sub { color: var(--text-dim); font-size: .85rem; margin-bottom: .75rem; }
  .sheet dl { display: grid; grid-template-columns: auto 1fr; gap: .2rem .8rem; margin: 0 0 .85rem; font-size: .88rem; }
  .sheet dt { color: var(--text-dim); }
  .sheet dd { margin: 0; }
  .rules { white-space: pre-wrap; font-size: .88rem; border-top: 1px solid var(--ink-line); padding-top: .75rem; }
  .close { position: absolute; top: .5rem; right: .7rem; background: none; border: none;
           color: var(--text-dim); font-size: 1.5rem; cursor: pointer; line-height: 1; }
  @media (max-width: 560px) { .sheet { grid-template-columns: 1fr; } }

  /* ---- deck viewer ---- */
  .deck-head { margin-bottom: 1.4rem; }
  .deck-top { display: block; }
  .deck-cmdr { display: flex; gap: 1rem; float: right; margin: 0 0 1rem 2rem; }
  #view-decks .section-title, #view-decks .pend-panel, #view-decks .rules-panel { display: flow-root; }
  .deck-cmdr:empty { display: none; }
  .deck-cmdr figure { width: 250px; margin: 0; }
  .deck-cmdr .lbl { display: block; text-align: center; color: var(--gold); font-size: .75rem; letter-spacing: .08em; text-transform: uppercase; margin-bottom: .4rem; }
  .deck-cmdr .frame { box-shadow: 0 0 0 2px var(--gold), 0 8px 30px rgba(0,0,0,.6), 0 0 26px rgba(220,194,113,.35); }
  .deck-cmdr .meta { text-align: center; }
  .deck-cmdr { align-items: flex-end; }
  .deck-cmdr figure.companion { width: 165px; }
  .deck-cmdr figure.companion .lbl { color: #b9d8a6; }
  .deck-cmdr figure.companion .frame { box-shadow: 0 0 0 2px #8fbf73, 0 6px 22px rgba(0,0,0,.55); }
  .deck-need { color: var(--gold); font-weight: 700; }
  .deck-search { width: min(100%, 26rem); margin: .6rem 0 0; }
  .deck-search-note { margin: .3rem 0 0; min-height: 1em; }
  .rules-panel { border: 1px solid #8fbf73; border-radius: 6px; padding: .7rem 1rem; margin: .8rem 0 1.2rem; background: rgba(23,29,36,.85); }
  .rules-panel h3 { margin: 0 0 .4rem; font-weight: 400; font-size: 1rem; color: #b9d8a6; }
  .rule-line { font-size: .9rem; padding: .2rem 0; } .rule-line.warn { color: var(--red); } .rule-line.near { color: var(--text-dim); }
  @media (max-width: 860px) {
    .deck-cmdr { float: none; margin: 0 0 1rem; justify-content: center; }
    .deck-cmdr figure { width: min(46vw, 200px); }
    .deck-cmdr figure.companion { width: min(30vw, 130px); }
  }
  .deck-head h2 { margin: 0 0 .3rem; font-size: 1.5rem; font-weight: 400; }
  .deck-head p { margin: 0; color: var(--text-dim); font-size: .9rem; max-width: 68ch; }
  .deck-info { margin-top: .7rem; font-size: .85rem; color: var(--text-dim); }
  .deck-info b { color: var(--text); font-weight: 400; }
  .section-title { font-size: 1rem; margin: 1.8rem 0 .8rem; padding-bottom: .35rem;
                   border-bottom: 1px solid var(--ink-line); }
  .section-title:first-of-type { margin-top: 0; }

  /* ---- deck builder ---- */
  .builder { display: grid; grid-template-columns: 1fr 340px; gap: 1.6rem; align-items: start; }
  .builder .grid { grid-template-columns: repeat(auto-fill, minmax(148px, 1fr)); }
  .builder .card:hover .frame { box-shadow: 0 0 0 2px var(--gold); }
  .deckpanel {
    position: sticky; top: calc(var(--navh, 2.6rem) + 6rem);
    background: var(--ink-raised); border: 1px solid var(--ink-line); border-radius: 6px;
    padding: 1rem; max-height: calc(100vh - 8rem); overflow-y: auto;
  }
  .deckpanel h3 { margin: 0 0 .2rem; font-size: 1.05rem; font-weight: 400; }
  .deckpanel .count { color: var(--text-dim); font-size: .82rem; margin-bottom: .8rem; }
  .deckrow {
    display: flex; align-items: center; gap: .5rem; padding: .3rem 0;
    border-bottom: 1px solid var(--ink-line); font-size: .86rem;
  }
  .deckrow .nm { flex: 1 1 auto; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .stepper { display: flex; align-items: center; gap: .3rem; }
  .stepper button {
    width: 1.4rem; height: 1.4rem; border-radius: 3px; border: 1px solid var(--ink-line);
    background: var(--ink); color: var(--text); cursor: pointer; font-size: .8rem; line-height: 1;
  }
  .stepper button:hover { border-color: var(--gold); }
  .stepper .n { width: 1.4rem; text-align: center; }
  .deck-actions { display: flex; flex-wrap: wrap; gap: .4rem; margin-top: .9rem; }
  .deck-name-row { display: flex; gap: .4rem; margin-bottom: .7rem; }
  .deck-name-row input { flex: 1 1 auto; }
  .saved-list { margin-top: 1rem; border-top: 1px solid var(--ink-line); padding-top: .8rem; }
  .saved-row { display: flex; align-items: center; gap: .4rem; padding: .25rem 0; font-size: .85rem; }
  .saved-row .nm { flex: 1 1 auto; cursor: pointer; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .saved-row .nm:hover { color: var(--gold); }
  .empty-deck { color: var(--text-dim); font-size: .85rem; padding: .6rem 0; }
  .deckrow.bad .nm { color: var(--red); text-decoration: line-through; }
  /* cards already in the deck: animated rainbow border + badge */
  .card.in-deck .fwrap::before { content: ""; position: absolute; inset: -4px; border-radius: 7% / 5%; z-index: 0;
    background: linear-gradient(120deg, #ff5f9e, #ffd36b, #6bffb0, #62c8ff, #b28cff, #ff5f9e);
    background-size: 300% 300%; animation: deckGlow 4s linear infinite; }
  .card.in-deck .frame { z-index: 1; }
  @keyframes deckGlow { 0% { background-position: 0% 50%; } 100% { background-position: 300% 50%; } }
  .deck-n { position: absolute; left: 50%; bottom: .35rem; transform: translateX(-50%); z-index: 2; pointer-events: none;
            background: linear-gradient(90deg, #ff8ac2, #ffe17a, #8affc1, #7fd3ff, #c49bff); color: #101418;
            border-radius: 999px; padding: 0 .5rem; font: 800 .68rem/1.6 system-ui, sans-serif; white-space: nowrap; }
  .btabs { display: flex; gap: 1.2rem; border-bottom: 1px solid var(--ink-line); margin-bottom: 1rem; }
  .btabs button { background: none; border: none; color: var(--text-dim); font: inherit; padding: 0 0 .5rem; cursor: pointer;
                  border-bottom: 2px solid transparent; }
  .btabs button.active { color: var(--text); border-color: var(--gold); }
  .stacks { display: flex; gap: .7rem; overflow-x: auto; padding-bottom: 1rem; align-items: flex-start; }
  .stack { flex: 0 0 140px; width: 140px; }
  .stack-h { font-size: .85rem; margin-bottom: .45rem; color: var(--text); }
  .stack-h span { color: var(--text-dim); margin-left: .25rem; }
  .sc { position: relative; aspect-ratio: 488 / 680; border-radius: 4.75% / 3.5%; background: var(--ink-raised);
        box-shadow: 0 0 0 1px var(--ink-line), 0 -2px 6px rgba(0,0,0,.5); cursor: pointer; }
  .sc + .sc { margin-top: -158px; }
  .sc img { width: 100%; height: 100%; object-fit: cover; display: block; border-radius: inherit; }
  .sc:hover { box-shadow: 0 0 0 1px var(--ink-line), 0 -2px 6px rgba(0,0,0,.5), inset 0 0 0 2px var(--red); }   /* no raise: the card below stays reachable */
  .sc.lead { box-shadow: 0 0 0 2px var(--gold); cursor: default; }
  .sc.bad { box-shadow: 0 0 0 2px var(--red); opacity: .6; }
  .sc .qty { top: .3rem; right: .3rem; }
  .card.foil-art .frame { position: relative; }
  .card.foil-art .frame::after, .sc.foil::after { content: ""; position: absolute; inset: 0; border-radius: inherit; pointer-events: none;
    background: linear-gradient(115deg, rgba(255,0,128,.0) 20%, rgba(255,90,170,.35) 32%, rgba(255,220,90,.35) 40%,
                rgba(120,255,170,.35) 48%, rgba(90,200,255,.38) 56%, rgba(170,120,255,.35) 64%, rgba(255,0,128,0) 76%);
    background-size: 250% 250%; mix-blend-mode: color-dodge; opacity: .75; animation: bkFoil 6s linear infinite; }
  .sc-fb { height: 100%; display: grid; place-items: start center; padding: .45rem; text-align: center; font-size: .78rem;
           border-radius: inherit; background: #c8b48a; color: #111; }
  #hoverCard { position: fixed; z-index: 50; width: 300px; border-radius: 4.75% / 3.5%; pointer-events: none;
               box-shadow: 0 6px 24px rgba(0,0,0,.7); }
  #bdecklist .deckrow .nm { cursor: pointer; }
  #bdecklist .deckrow .nm:hover { color: var(--red); }
  #removeBad { width: 100%; margin-bottom: .6rem; border-color: var(--red); color: var(--red); }
  .cmdr-box { border: 1px solid var(--gold); border-radius: 4px; padding: .45rem .6rem; margin-bottom: .8rem; font-size: .9rem; }
  .cmdr-box .lbl { display: block; color: var(--text-dim); font-size: .7rem; text-transform: uppercase; letter-spacing: .06em; }
  .cmdr-box .ci { color: var(--gold); font: 700 .75rem system-ui, sans-serif; margin-left: .3rem; }
  .cmdr-box { cursor: pointer; }
  .cmdr-box img { display: block; width: 100%; max-width: 220px; margin: .35rem auto .4rem; border-radius: 4.75% / 3.5%; }
  .pick-note { border: 1px solid var(--gold); color: var(--gold); border-radius: 6px; padding: .6rem .8rem; margin-bottom: 1rem; font-size: .9rem; }
  .mix { display: flex; flex-wrap: wrap; gap: .25rem .7rem; font-size: .78rem; color: var(--text-dim); margin-bottom: .6rem; }
  .mix b { color: var(--text); font-weight: 600; }
  .mix .low b { color: #f0a35e; }
  .sg-mini { color: var(--text-dim); font-size: .75rem; text-transform: uppercase; letter-spacing: .06em; margin: .8rem 0 .2rem; }
  #bsuggest { border: 1px solid var(--ink-line); border-radius: 6px; padding: .9rem 1rem 1.2rem; margin-bottom: 1.4rem; background: rgba(23,29,36,.75); }
  .sg-head { display: flex; justify-content: space-between; align-items: baseline; }
  .sg-head h3 { margin: 0; font-weight: 400; font-size: 1.1rem; }
  .sg-title { margin: 1.1rem 0 .55rem; font-weight: 400; font-size: .95rem; border-bottom: 1px solid var(--ink-line); padding-bottom: .25rem; }
  .sg-title span { color: var(--text-dim); font-size: .8rem; margin-left: .4rem; }
  .sg-note { color: var(--text-dim); font-size: .88rem; margin: .6rem 0 0; }
  .reason { font-size: .72rem; line-height: 1.25; color: var(--text-dim); margin-top: .3rem; }
  @media (max-width: 860px) {
    .builder { grid-template-columns: 1fr; }
    .deckpanel { position: static; max-height: none; }
  }
  /* ---- layout fixes that also matter on phones ---- */
  .builder > div { min-width: 0; }
  .controls-inner > * { min-width: 0; }
  select { max-width: 100%; }
  #deckPicker { width: 100%; }
  .modes { overflow-x: auto; scrollbar-width: none; }
  .modes::-webkit-scrollbar { display: none; }
  .mode { white-space: nowrap; flex: 0 0 auto; }
  .filters-btn { display: none; }
  #blistWrap summary { cursor: pointer; color: var(--text-dim); font-size: .85rem; padding: .35rem 0; }
  #blistWrap summary:hover { color: var(--text); }
  #bbar { display: none; }

  @media (max-width: 640px) {
    html { scroll-padding-top: 4rem; }
    header { padding: 1rem .9rem 0; }
    h1 { font-size: 1.75rem; }
    .tally { font-size: .82rem; margin-top: .2rem; }
    .asof { font-size: .7rem; margin-bottom: .6rem; }
    .modes { gap: 1.15rem; }
    .mode { font-size: .95rem; padding-bottom: .55rem; }
    .controls { padding: .55rem .9rem; }
    .controls-inner { gap: .45rem; }
    input[type=search], input[type=text], select { font-size: 16px; padding: .42rem .55rem; }  /* 16px stops iPhone zooming in */
    input[type=search] { flex: 1 1 8rem; min-width: 0; }
    .filters-btn { display: inline-block; }
    .controls .fx { display: none; }
    .controls.open .fx { display: flex; }
    .controls.open select.fx { display: block; flex: 1 1 45%; }
    .controls.open .spacer.fx { display: none; }
    .pips { flex-wrap: wrap; }
    .pip { width: 2.1rem; height: 2.1rem; }
    main { padding: 1rem .9rem 6rem; }
    .grid { grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 1rem .7rem; }
    .grid.small, .builder .grid { grid-template-columns: repeat(3, minmax(0, 1fr)); gap: .75rem .5rem; }
    .card .nm-top { font-size: .8rem; margin-bottom: .3rem; }
    .meta { font-size: .72rem; }
    .qty { top: -.45rem; right: -.35rem; font-size: .7rem; }
    .deck-head h2 { font-size: 1.25rem; }
    .deck-info { font-size: .8rem; }
    .reason { font-size: .66rem; }
    /* deck builder: the deck panel shows on the Deck grid tab; on Add cards a bar at the bottom */
    body[data-mode="builder"]:not(.deck-tab) .deckpanel { display: none; }
    body.deck-tab .builder { display: flex; flex-direction: column; align-items: stretch; }
    body[data-mode="builder"]:not(.deck-tab) #bbar {
      display: flex; position: fixed; left: 0; right: 0; bottom: 0; z-index: 30; gap: .5rem; align-items: center;
      padding: .6rem .9rem calc(.6rem + env(safe-area-inset-bottom)); background: rgba(16,20,24,.96);
      border-top: 1px solid var(--ink-line); backdrop-filter: blur(8px); }
    #bbarN { flex: 1 1 auto; font-size: .9rem; }
    .cmdr-box img { max-width: 120px; }
    .stack { flex-basis: 100px; width: 100px; }
    .sc + .sc { margin-top: -112px; }
    .stack-h { font-size: .78rem; }
    .deck-actions .btn { flex: 1 1 auto; }
    .bk-spread { padding: .5rem; }
    .bk-page { padding: 0 .2rem; }
    .bk-grid { gap: .3rem; }
    .bk-decks { font-size: .6rem; }
    .pr-chart svg { height: 100px; }
    .pr-chart .big { font-size: 1.3rem; }
    .pr-chart .chg { display: block; margin: .2rem 0 0; }
  }
  @media (prefers-reduced-motion: reduce) { * { animation: none !important; transition: none !important; } }


  /* ---- prices ---- */
  .pr-cols { display: grid; grid-template-columns: 1fr 1fr; gap: 1.6rem; }
  @media (max-width: 860px) { .pr-cols { grid-template-columns: 1fr; } }
  .pr-h { font-size: 1rem; font-weight: 400; margin: 0 0 .5rem; padding-bottom: .3rem; border-bottom: 1px solid var(--ink-line); }
  .pr-h.up { color: var(--green); } .pr-h.down { color: var(--red); }
  .pr-row { display: grid; grid-template-columns: 42px 1fr auto; gap: .65rem; align-items: center; padding: .4rem 0;
            border-bottom: 1px solid var(--ink-line); cursor: pointer; }
  .pr-row:hover .pr-nm { color: var(--gold); }
  .pr-row img, .pr-row .pr-ph { width: 42px; aspect-ratio: 488 / 680; border-radius: 4.75% / 3.5%; object-fit: cover; background: var(--ink-raised); display: block; }
  .pr-nm { font-size: .9rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .pr-sub { color: var(--text-dim); font-size: .76rem; }
  .pr-num { text-align: right; font: 600 .82rem/1.35 system-ui, sans-serif; white-space: nowrap; }
  .pr-num .up { color: var(--green); } .pr-num .down { color: var(--red); }
  .pr-num small { display: block; color: var(--text-dim); font-weight: 400; }
  .pr-spark { display: block; margin-top: .15rem; }
  .pr-chart { border: 1px solid var(--ink-line); border-radius: 6px; padding: .8rem 1rem; margin-bottom: 1.4rem; background: rgba(23,29,36,.75); }
  .pr-chart .big { font-size: 1.6rem; }
  .pr-chart .chg { font: 600 .9rem system-ui, sans-serif; margin-left: .5rem; }
  .pr-chart svg { width: 100%; height: 140px; display: block; margin-top: .5rem; }
  .up { color: var(--green); } .down { color: var(--red); }

  /* ---- want list / what's new / card location ---- */
  .w-grid .meta { display: flex; flex-direction: column; gap: .1rem; }
  .w-line { font-size: .95rem; } .w-line .up { color: var(--green); } .w-line .down { color: var(--red); }
  .w-row { display: grid; grid-template-columns: 64px 1fr auto; gap: .8rem; align-items: center; padding: .6rem 0;
           border-bottom: 1px solid var(--ink-line); cursor: pointer; }
  .w-row img, .w-row .pr-ph { width: 64px; aspect-ratio: 488 / 680; border-radius: 4.75% / 3.5%; object-fit: cover; display: block; background: var(--ink-raised); }
  .w-row:hover .pr-nm { color: var(--gold); }
  .w-hit { display: inline-block; margin-top: .25rem; background: var(--green); color: #101418; border-radius: 999px; padding: 0 .5rem;
           font: 700 .7rem/1.6 system-ui, sans-serif; }
  .pend { border: 1px solid var(--gold); border-radius: 10px; padding: .9rem 1rem 1rem; margin: .6rem 0 1.4rem; }
  .pend h3 { margin: 0 0 .2rem; font-size: 1.05rem; font-weight: 400; color: var(--gold); }
  .pend-tools { display: flex; flex-wrap: wrap; gap: .5rem; align-items: center; margin: .6rem 0 .2rem; }
  .pend-group { margin: 1rem 0 .3rem; font-size: .8rem; letter-spacing: .08em; text-transform: uppercase; color: var(--muted, #aaa); }
  .pend-card .pc-line { font-size: .78rem; line-height: 1.25; margin-top: .25rem; word-break: break-word; }
  .pend-card .pc-line small { opacity: .75; }
  .pend-card .pc-ctl { display: flex; align-items: center; gap: .3rem; margin-top: .3rem; flex-wrap: wrap; }
  .pend-card .pc-ctl button { min-width: 2rem; padding: .2rem .45rem; }
  .pend-card .pc-q { min-width: 1.6rem; text-align: center; font-weight: 600; }
  .pend-card .pc-foil { display: inline-flex; align-items: center; gap: .25rem; font-size: .8rem; cursor: pointer; padding: .15rem .3rem; }
  .pend-card .pc-foil input { width: 1.05rem; height: 1.05rem; margin: 0; accent-color: var(--gold); }
  .pend-card.changed .frame { outline: 2px solid var(--gold); outline-offset: 2px; }
  .pend-card.removed { opacity: .35; }
  .pend-card .pc-tag { font-size: .7rem; color: var(--gold); }
  .pend-foot { display: flex; flex-wrap: wrap; gap: .6rem; align-items: center; margin-top: 1.1rem; }
  #pendDlg { max-width: 560px; width: 94vw; }
  #pendDlg .alts { display: grid; grid-template-columns: repeat(auto-fill, minmax(92px, 1fr)); gap: .5rem; margin: .5rem 0 .8rem; }
  #pendDlg .alts button { padding: 0; border: 2px solid transparent; background: none; cursor: pointer; border-radius: 6px; }
  #pendDlg .alts button:hover, #pendDlg .alts button.sel { border-color: var(--gold); }
  #pendDlg .alts img { width: 100%; border-radius: 5px; display: block; }
  #pendDlg .alts span { font-size: .7rem; display: block; text-align: center; }
  #pendDlg .look { display: flex; gap: .4rem; }
  #pendDlg .look input { flex: 1; min-width: 0; }
  #pendDlg .prev { display: flex; gap: .8rem; align-items: flex-start; margin-top: .7rem; min-height: 1rem; }
  #pendDlg .prev img { width: 150px; border-radius: 7px; }
  .n-entry { border-bottom: 1px solid var(--ink-line); padding: 1rem 0; }
  .n-entry h3 { margin: 0 0 .15rem; font-size: 1rem; font-weight: 400; }
  .n-entry .pr-sub { margin-bottom: .6rem; }
  .n-list { margin: .1rem 0 0; padding-left: 1.1rem; }
  .n-list li { margin: .2rem 0; line-height: 1.35; }
  .n-time { margin-left: .5rem; font-size: .75rem; opacity: .6; }
  .n-plus { position: absolute; top: .3rem; left: .3rem; z-index: 2; background: var(--green); color: #101418; border-radius: 999px;
            padding: 0 .4rem; font: 700 .7rem/1.5 system-ui, sans-serif; }
  .n-minus { color: var(--red); font-size: .85rem; margin-top: .5rem; }
  .loc { border-top: 1px solid var(--ink-line); padding-top: .6rem; margin: 0 0 .85rem; font-size: .88rem; }
  .loc b { color: var(--gold); font-weight: 400; }
  .loc div { margin: .1rem 0; }

  /* ---- do I own this? ---- */
  #ckIn { width: 100%; background: var(--ink-raised); border: 1px solid var(--ink-line); color: var(--text); border-radius: 3px;
          padding: .6rem .7rem; font: .9rem/1.45 ui-monospace, Menlo, Consolas, monospace; resize: vertical; }
  .ck-sum { margin: 1.2rem 0 .4rem; font-size: 1rem; }
  .ck-h { font-size: 1rem; font-weight: 400; margin: 1.5rem 0 .3rem; padding-bottom: .3rem; border-bottom: 1px solid var(--ink-line); }
  .ck-h span { color: var(--text-dim); font-size: .82rem; margin-left: .3rem; }
  .ck-row { display: grid; grid-template-columns: auto 46px 1fr auto; gap: .65rem; align-items: center; padding: .45rem 0;
            border-bottom: 1px solid var(--ink-line); }
  .ck-row.nobox { grid-template-columns: 46px 1fr auto; }
  .ck-row img, .ck-row .pr-ph { width: 46px; aspect-ratio: 488 / 680; border-radius: 4.75% / 3.5%; object-fit: cover; display: block; background: var(--ink-raised); cursor: pointer; }
  .ck-row input[type=checkbox] { width: 1.15rem; height: 1.15rem; accent-color: var(--gold); }
  .ck-tg { display: block; margin-left: auto; width: 5.2rem; background: var(--ink); border: 1px solid var(--ink-line); color: var(--text); border-radius: 3px; padding: .25rem .35rem; font-size: .85rem; margin-top: .25rem; }
  .ck-loc { color: var(--gold); font-size: .76rem; }
  .ck-list { color: var(--text-dim); font-size: .88rem; }
  .ck-pick { padding: .1rem 0; font-size: .8rem; }
  #ppSearch { display: block; width: calc(100% - 2.5rem); margin: .5rem 1.25rem 0; }
  .pp-filters { display: flex; flex-wrap: wrap; gap: .4rem; align-items: center; margin: .5rem 1.25rem 0; }
  .pp-filters select { flex: 1 1 9rem; }
  @media (max-width: 640px) { .pp-filters select { flex: 1 1 42%; min-width: 0; } #ppSearch, .pp-filters { margin-left: 1rem; margin-right: 1rem; } #ppSearch { width: calc(100% - 2rem); } }
  .sheet-acts { margin: 0 0 .8rem; }
  .card.pend-out .frame { opacity: .35; }
  .card.pick-used { cursor: default; }
  .card.pick-used .frame { opacity: .3; filter: grayscale(1); }
  .card.pick-used .reason { opacity: .5; }
  .pend-tag.own { background: var(--gold); left: auto; right: .3rem; }
  .w-own { color: var(--gold); font-size: .85rem; line-height: 1.3; }
  .pend-tag.used { background: var(--grey); }
  .prop { margin: 0 0 2rem; } .prop-group { margin: 1.2rem 0 .4rem; color: var(--gold); font-weight: 600; }
  .prop-row { margin: .6rem 0 1rem; } .prop-name { display: flex; gap: .6rem; align-items: baseline; flex-wrap: wrap; margin-bottom: .3rem; }
  .prop-strip { display: flex; gap: .6rem; overflow-x: auto; padding-bottom: .3rem; }
  .prop-opt { margin: 0; flex: 0 0 9.5rem; position: relative; cursor: zoom-in; }
  .prop-opt img { width: 100%; border-radius: 4.5%; display: block; }
  .prop-opt.now img { outline: 2px solid var(--gold); outline-offset: 1px; }
  .prop-opt .lbl { position: absolute; top: .3rem; left: .3rem; z-index: 2; border-radius: 999px; padding: 0 .45rem; font: 800 .68rem/1.6 system-ui, sans-serif; background: rgba(16,20,24,.85); color: #fff; }
  .prop-opt figcaption { font-size: .75rem; line-height: 1.3; margin-top: .25rem; color: var(--muted, #aaa); }
  .pend-tag.loc { background: rgba(16,20,24,.82); color: #fff; top: auto; bottom: .3rem; }
  /* ---- Put away tab ---- */
  .pa-tot { display: flex; flex-wrap: wrap; gap: .4rem .9rem; padding: .7rem .9rem; margin: 0 0 1rem; border: 1px solid var(--ink-line);
            border-radius: 10px; font-size: .9rem; color: var(--text-dim); }
  .pa-tot b { color: var(--text); }
  .pa-tot .ok { color: var(--green); } .pa-tot .bad { color: var(--red); }
  .pa-phase { font-size: 1.15rem; margin: 2rem 0 .3rem; color: var(--gold); }
  .pa-phase small { display: block; color: var(--text-dim); font-size: .85rem; font-weight: 400; margin-top: .2rem; }
  .pa-grp { margin: 1.2rem 0 .5rem; padding-bottom: .3rem; border-bottom: 1px solid var(--ink-line); display: flex;
            justify-content: space-between; gap: .6rem; align-items: baseline; }
  .pa-grp .cnt { color: var(--text-dim); font-size: .85rem; white-space: nowrap; }
  .pa-grp.done { opacity: .55; }
  .pa-grp[hidden], .grid[hidden] { display: none !important; }
  .pa-grp.done .cnt { color: var(--green); }
  .card.pa-done .frame { opacity: .3; filter: grayscale(1); }
  .pa-check { position: absolute; top: .3rem; right: .3rem; z-index: 3; width: 1.7rem; height: 1.7rem; border-radius: 50%;
              border: 2px solid #fff; background: rgba(16,20,24,.6); display: grid; place-items: center; font-weight: 900; color: transparent; }
  .card.pa-done .pa-check { background: var(--green); border-color: var(--green); color: #101418; }
  .pa-route { display: block; font-size: .74rem; line-height: 1.35; color: var(--text-dim); margin-top: .25rem; }
  .pa-route b { color: var(--text); font-weight: 600; }
  .pa-q { position: absolute; top: .3rem; left: .3rem; z-index: 2; border-radius: 999px; padding: 0 .5rem;
          font: 800 .8rem/1.7 system-ui, sans-serif; background: var(--gold); color: #101418; }
  .pa-pile { position: absolute; left: 4%; right: 4%; bottom: 6%; z-index: 3; text-align: center; border-radius: 8px;
             padding: .3rem .25rem; font: 900 .95rem/1.15 system-ui, sans-serif; color: #101418; box-shadow: 0 2px 8px rgba(0,0,0,.5); }
  .card.pa-done .pa-pile { opacity: .5; }
  .pa-route { font-size: .95rem !important; line-height: 1.35 !important; }
  .pa-to { display: block; font-size: 1.05rem; font-weight: 700; color: var(--text); margin-top: .15rem; }
  .pa-piles { display: flex; flex-wrap: wrap; gap: .45rem; margin: 0 0 1rem; }
  .pa-piles-h { flex-basis: 100%; color: var(--text-dim); font-size: .9rem; }
  .pa-chip { display: inline-flex; align-items: center; gap: .35rem; border: 2px solid; border-radius: 999px; padding: .15rem .6rem; font-size: .9rem; }
  .pa-chip i, .pa-pile-h i { display: inline-block; width: .8rem; height: .8rem; border-radius: 50%; margin-right: .35rem; vertical-align: middle; }
  .pa-pile-h { font-size: 1.25rem; margin-top: 2.2rem; }
  .pa-sub { margin: 1rem 0 .4rem; color: var(--gold); font-weight: 700; font-size: 1rem; }
  .pa-find { width: 100%; max-width: 30rem; margin: .3rem 0 .6rem; padding: .6rem .8rem; font-size: 1rem; }
  @media (max-width: 640px) { .pa-pile { font-size: .8rem; } .pa-to { font-size: .95rem; } }
  .pa-nb { display: grid; gap: .35rem; margin-top: .45rem; }
  .pa-nbrow small { display: block; color: var(--text-dim); font-size: .75rem; margin-bottom: .1rem; }
  .pa-nbimg { position: relative; height: 2.6rem; overflow: hidden; border-radius: 6px; border: 1px dashed var(--ink-line); background: #101418; }
  .pa-nbimg img { width: 100%; display: block; opacity: .55; }
  .pa-nbimg b { position: absolute; left: .4rem; right: .4rem; bottom: .2rem; font-size: .82rem; line-height: 1.2; color: #fff;
                text-shadow: 0 1px 3px #000, 0 0 6px #000; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .pa-same { font-size: .82rem; color: var(--gold); font-weight: 700; }
  .pa-pilehd { font-size: .8rem; font-weight: 800; color: var(--text); text-transform: uppercase; letter-spacing: .03em; }
  .pa-ord { display: inline-block; font-weight: 800; color: #101418; background: var(--gold); border-radius: 6px; padding: 0 .4rem; margin-bottom: .2rem; }
  button.pa-chip { background: none; color: var(--text); cursor: pointer; font: inherit; font-size: .9rem; border-color: var(--gold); }
  button.pa-chip.off { opacity: .4; text-decoration: line-through; border-color: var(--ink-line); }
  .pa-sub[hidden], [hidden].grid, div[hidden] { display: none !important; }
  #paStep3 { display: block; scroll-margin-top: calc(var(--navh, 2.6rem) + 1rem); }
  .pa-info { padding: .6rem .8rem; margin: .5rem 0; border-left: 3px solid var(--gold); color: var(--text-dim); font-size: .9rem; }
  .bk-pocket.pa-ch { outline: 3px solid var(--green); outline-offset: 2px; cursor: pointer; }
  .bk-pocket.pa-ch.out { outline-color: var(--red); }
  .bk-pocket.pa-ch.qty, .bk-pocket.pa-ch.swap { outline-color: var(--gold); }
  .bk-pocket.pa-dim { opacity: .45; }
  .bk-pocket .pa-lbl { position: absolute; left: 4%; right: 4%; bottom: 18%; z-index: 3; text-align: center; border-radius: 6px;
                       padding: .15rem .2rem; font: 800 .66rem/1.25 system-ui, sans-serif; background: rgba(16,20,24,.88); color: #fff; }
  .bk-pocket.pa-done img, .bk-pocket.pa-done .bk-fb { opacity: .3; filter: grayscale(1); }
  .bk-pocket.pa-done .pa-lbl { background: var(--green); color: #101418; }
  .pa-actions { display: flex; flex-wrap: wrap; gap: .6rem; margin: 1.5rem 0 3rem; }
  details.pa-more summary { cursor: pointer; color: var(--text-dim); font-size: .88rem; margin: .3rem 0; }
  details.pa-more ul { margin: .3rem 0 0 1.1rem; padding: 0; font-size: .85rem; color: var(--text-dim); }
  .deck-group { display: flex; flex-wrap: wrap; gap: .4rem; align-items: center; margin: .6rem 0 .2rem; }
  .pend-tag { position: absolute; top: .3rem; left: .3rem; z-index: 2; border-radius: 999px; padding: 0 .45rem; font: 800 .68rem/1.6 system-ui, sans-serif; color: #101418; }
  .pend-tag.out { background: var(--red); } .pend-tag.in { background: var(--green); }
  .pend-tag.built { background: var(--gold); } .reason.built-note { color: var(--gold); font-size: .8rem; }
  .pend-panel { border: 1px solid var(--gold); border-radius: 6px; padding: .8rem 1rem; margin: .8rem 0 1.2rem; background: rgba(23,29,36,.85); }
  .pend-panel h3 { margin: 0 0 .4rem; font-weight: 400; font-size: 1rem; color: var(--gold); }
  .pend-line { font-size: .9rem; padding: .1rem 0; } .pend-line.out { color: var(--red); } .pend-line.in { color: var(--green); }
  #prints { max-width: 980px; max-height: 88vh; overflow-y: auto; }
  .pp-head { padding: 1rem 1.25rem .2rem; }
  .pp-back { display: block; margin: 0 0 .4rem; padding: 0; font-size: .9rem; }
  .pp-head h2 { margin: 0; font-weight: 400; font-size: 1.2rem; padding-right: 2rem; }
  #ppGrid { padding: .6rem 1.25rem 1.25rem; }
  .pp-cap { font-size: .74rem; line-height: 1.3; margin-top: .3rem; color: var(--text-dim); }
  .pp-cap b { color: var(--text); font-weight: 400; }
  .pp-btns { display: flex; flex-wrap: wrap; gap: .25rem; margin-top: .3rem; }
  .pp-btns button { flex: 1 1 auto; background: var(--ink); border: 1px solid var(--ink-line); color: var(--text); border-radius: 3px;
                    padding: .25rem .3rem; font: 600 .74rem system-ui, sans-serif; cursor: pointer; }
  .pp-btns button:hover { border-color: var(--gold); color: var(--gold); }
  .pp-btns button.on, .pp-btns button.foil.on { border-color: var(--gold); color: #101418; background: var(--gold); }
  .pp-head { display: block; }
  #ppDone { margin-top: .5rem; }
  .ck-picks { padding: 0 0 .5rem 2.2rem; border-bottom: 1px solid var(--ink-line); }
  .ck-picks:empty { display: none; }
  .ck-sel { display: grid; grid-template-columns: 1fr auto auto auto; gap: .5rem; align-items: center; padding: .25rem 0; font-size: .82rem; }
  .ck-sel .ck-tg { margin: 0; }
  .ck-sel-p { font: 600 .8rem system-ui, sans-serif; }
  .ck-foil { color: #f0a35e; font-weight: 600; }
  .pp-btns button.foil { background: linear-gradient(90deg, rgba(255,138,194,.25), rgba(255,225,122,.25), rgba(138,255,193,.25), rgba(127,211,255,.25)); }
  .ck-bar { display: flex; flex-wrap: wrap; gap: .4rem; margin: .7rem 0 .2rem; }
  @media (max-width: 640px) { #ckIn { font-size: 16px; } }

  /* ---- Chocobo binder ---- */
  .bk-spread { display: grid; grid-template-columns: 1fr 1fr; position: relative; margin: 0 0 1.5rem;
               padding: .9rem; background: #12171d; border: 1px solid var(--ink-line); border-radius: 8px; }
  .bk-spread:before { content: ""; position: absolute; left: 50%; top: .6rem; bottom: .6rem; width: 3px;
                      margin-left: -1.5px; background: var(--ink-line); border-radius: 2px; }
  .bk-page { padding: 0 .6rem; }
  .bk-ph { display: flex; justify-content: space-between; gap: .6rem; color: var(--text-dim); font-size: .8rem; margin-bottom: .4rem; }
  .bk-ph b { color: var(--gold); font-weight: 400; }
  .bk-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: .45rem; }
  .bk-pocket { position: relative; aspect-ratio: 488 / 680; border-radius: 4.75% / 3.5%;
               background: var(--ink-raised); box-shadow: 0 0 0 1px var(--ink-line); cursor: pointer; }
  .bk-pocket.mythic { box-shadow: 0 0 0 2px #e8893a; }
  .bk-pocket img { width: 100%; height: 100%; object-fit: cover; display: block; border-radius: inherit; }
  .bk-pocket.spare { box-shadow: none; border: 1px dashed var(--ink-line); background: transparent; cursor: default;
                     display: grid; place-items: center; color: var(--text-dim); font-size: .8rem; font-style: italic; }
  .bk-fb { position: absolute; inset: 0; border-radius: inherit; padding: .5rem; display: flex; flex-direction: column; justify-content: space-between;
           color: #111; font-size: .8rem; line-height: 1.25; }
  .bk-fb small { font-size: .7rem; }
  .bk-price { position: absolute; right: .3rem; bottom: .3rem; background: rgba(16,20,24,.88);
              border: 1px solid var(--ink-line); border-radius: 2px; padding: 0 .3rem;
              font: 600 .7rem/1.5 system-ui, sans-serif; pointer-events: none; }
  body.bk-hide-price .bk-price { display: none; }
  .bk-decks { position: absolute; left: 6%; right: 6%; top: 40%; z-index: 1; pointer-events: none;
              background: rgba(16,20,24,.86); border: 1px solid var(--gold); border-radius: 3px;
              color: var(--gold); text-align: center; padding: .2rem .3rem;
              font: 700 .74rem/1.25 system-ui, sans-serif; text-shadow: 0 1px 2px #000; }
  .bk-decks small { display: block; color: var(--text-dim); font-weight: 600; font-size: .62rem;
                    letter-spacing: .05em; text-transform: uppercase; }
  .bk-decks .bk-stay { color: #9fd6a8; margin-top: .15rem; }
  .bk-decks.shared { border-color: #e8893a; color: #f0a35e; }
  .bk-decks.shared small { color: #f0a35e; }
  body.bk-hide-decks .bk-decks { display: none; }
  /* foil: rainbow sheen over the art plus a FOIL tag */
  .bk-pocket.foil { box-shadow: 0 0 0 2px #b9e4ff, 0 0 12px rgba(185,228,255,.55); }
  .bk-pocket.foil.mythic { box-shadow: 0 0 0 2px #e8893a, 0 0 12px rgba(185,228,255,.6); }
  .bk-pocket.foil::after { content: ""; position: absolute; inset: 0; border-radius: inherit; pointer-events: none;
    background: linear-gradient(115deg, rgba(255,0,128,.0) 20%, rgba(255,90,170,.35) 32%, rgba(255,220,90,.35) 40%,
                rgba(120,255,170,.35) 48%, rgba(90,200,255,.38) 56%, rgba(170,120,255,.35) 64%, rgba(255,0,128,0) 76%);
    background-size: 250% 250%; mix-blend-mode: color-dodge; opacity: .75; animation: bkFoil 6s linear infinite; }
  @keyframes bkFoil { 0% { background-position: 100% 0; } 100% { background-position: -150% 0; } }
  .bk-foil { position: absolute; bottom: .3rem; left: .3rem; z-index: 2; pointer-events: none;
             background: linear-gradient(90deg, #ff8ac2, #ffe17a, #8affc1, #7fd3ff, #c49bff); color: #101418;
             border-radius: 2px; padding: 0 .3rem; font: 800 .62rem/1.5 system-ui, sans-serif; letter-spacing: .06em; }
  .bk-qty { position: absolute; top: -.45rem; right: -.45rem; z-index: 2; background: #101418; border: 1px solid var(--gold);
            color: var(--gold); border-radius: 999px; padding: 0 .4rem; font: 700 .76rem/1.5 system-ui, sans-serif;
            box-shadow: 0 1px 5px rgba(0,0,0,.7); pointer-events: none; }
  .bk-blank { display: grid; place-items: center; min-height: 12rem; margin: 0 .6rem; border: 1px dashed var(--ink-line);
              border-radius: 6px; color: var(--text-dim); font-style: italic; font-size: .85rem; }
  .bk-toggle { display: flex; align-items: center; gap: .4rem; color: var(--text-dim); font-size: .88rem; cursor: pointer; }
  @media (max-width: 860px) {
    .bk-spread { grid-template-columns: 1fr; }
    .bk-spread:before { display: none; }
    .bk-page + .bk-page, .bk-page + .bk-blank { margin-top: 1rem; }
  }
</style>
</head>
<body>

<header>
  <h1>Card catalog</h1>
  <p class="tally"><b id="shown">0</b> cards shown &middot; <b id="copies">0</b> copies &middot; <b id="value">$0</b> at lowest listed price</p>
  <p class="asof">Card data, images and prices from Scryfall &middot; built __ASOF__</p>
</header>
<div class="modebar"><nav class="modes">
    <button class="mode active" data-mode="collection" type="button">Collection</button>
    <button class="mode" data-mode="check" type="button">Do I own this?</button>
    <button class="mode" data-mode="decks" type="button">My decks</button>
    <button class="mode" data-mode="builder" type="button">Build a deck</button>
    <button class="mode" data-mode="binder" type="button">Chocobo Binder</button>
    <button class="mode" data-mode="prices" type="button">Prices</button>
    <button class="mode" data-mode="wants" type="button">Want list</button>
    <button class="mode" data-mode="news" type="button">What's new</button>
    <button class="mode" data-mode="putaway" type="button">Put away</button>
  </nav></div>

<div class="controls" id="collectionControls">
  <div class="controls-inner">
    <input type="search" id="q" placeholder='Search words, e.g. enchantment token, "draw a card", t:aura o:flying' autocomplete="off">
    <button class="btn filters-btn" type="button">Filters</button>
    <div class="pips fx" id="pips"></div>
    <select id="ctype" class="fx"><option value="">Any type</option></select>
    <select id="rarity" class="fx"><option value="">Any rarity</option></select>
    <select id="format" class="fx">
      <option value="">Any format</option>
      <option value="std">Standard legal</option>
      <option value="mod">Modern legal</option>
    </select>
    <select id="set" class="fx"><option value="">Any set</option></select>
    <select id="phys" class="fx"><option value="">Any physical section</option></select>
    <select id="sort" class="fx">
      <option value="color">Sort: colour, then name</option>
      <option value="name">Sort: name</option>
      <option value="mv">Sort: mana value, low to high</option>
      <option value="mvdesc">Sort: mana value, high to low</option>
      <option value="price">Sort: price, high to low</option>
      <option value="qty">Sort: most copies</option>
      <option value="set">Sort: set</option>
      <option value="recent">Sort: recently added</option>
    </select>
    <div class="spacer fx"></div>
    <button class="reset fx" id="reset" type="button">Clear filters</button>
  </div>
</div>

<div class="controls" id="decksControls" hidden>
  <div class="controls-inner">
    <select id="deckPicker"></select>
  </div>
</div>

<div class="controls" id="binderControls" hidden>
  <div class="controls-inner">
    <select id="bkJump"><option value="">Jump to&hellip;</option></select>
    <label class="bk-toggle"><input type="checkbox" id="bkPrice" checked> Show prices</label>
    <label class="bk-toggle"><input type="checkbox" id="bkDecks" checked> Show decks</label>
  </div>
</div>

<div class="controls" id="pricesControls" hidden>
  <div class="controls-inner">
    <select id="prPeriod" title="Compare with">
      <option value="1">Since yesterday</option>
      <option value="7" selected>Past 7 days</option>
      <option value="30">Past 30 days</option>
      <option value="90">Past 90 days</option>
      <option value="0">Since tracking began</option>
    </select>
    <button class="btn filters-btn" type="button">Filters</button>
    <select id="prSort" class="fx" title="Rank by">
      <option value="pct">Rank by % change</option>
      <option value="usd">Rank by $ change per card</option>
      <option value="val">Rank by $ change &times; your copies</option>
    </select>
    <select id="prMin" class="fx" title="Only cards worth at least">
      <option value="0.5">Cards worth $0.50+</option>
      <option value="1" selected>Cards worth $1+</option>
      <option value="5">Cards worth $5+</option>
      <option value="0">All cards</option>
    </select>
    <input type="search" id="prQ" placeholder="Find a card&hellip;" autocomplete="off">
  </div>
</div>

<div class="controls" id="builderControls" hidden>
  <div class="controls-inner">
    <select id="bfmt" title="Format">
      <option value="">Any format</option>
      <option value="cmd">Commander</option>
      <option value="std">Standard</option>
      <option value="mod">Modern</option>
    </select>
    <button class="btn primary" id="bcmdrBtn" type="button" hidden>Choose commander</button>
    <input type="search" id="bq" placeholder='Search, e.g. add white mana -lands' autocomplete="off">
    <button class="btn filters-btn" type="button">Filters</button>
    <div class="pips fx" id="bpips"></div>
    <select id="btype" class="fx"><option value="">Any type</option></select>
    <select id="brarity" class="fx"><option value="">Any rarity</option></select>
    <div class="spacer fx"></div>
    <button class="reset fx" id="breset" type="button">Clear filters</button>
  </div>
</div>

<main>

  <section id="view-collection">
    <div class="grid" id="grid"></div>
    <div id="sentinel"></div>
    <div class="empty" id="empty" hidden>
      <b>Nothing matches those filters.</b>
      Try clearing one of them, or search a different word.
    </div>
  </section>

  <section id="view-decks" hidden>
    <div class="deck-head deck-top" id="deckTop">
      <div class="deck-cmdr" id="deckCmdr"></div>
      <div class="deck-text">
        <h2 id="deckName"></h2>
        <p id="deckBlurb"></p>
        <div class="deck-info" id="deckInfo"></div>
      </div>
    </div>
    <div id="deckBody"></div>
  </section>

  <section id="view-builder" hidden>
    <div class="builder">
      <div>
        <div class="pick-note" id="beditNote" hidden></div>
        <div class="btabs">
          <button type="button" id="tabAdd" class="active">Add cards</button>
          <button type="button" id="tabDeck">Deck grid <span id="tabDeckN"></span></button>
        </div>
        <div id="bdeckgrid" hidden></div>
        <div class="pick-note" id="bsharedNote" hidden></div>
        <div class="pick-note" id="bpickNote" hidden>Pick your commander: these are the legendary creatures (and other commander-eligible cards) you own. Click one to make it your commander. Search, colour and type filters still work.</div>
        <div id="bsuggest" hidden></div>
        <div class="grid small" id="bgrid"></div>
        <div id="bsentinel"></div>
      </div>
      <div class="deckpanel">
        <div class="deck-name-row">
          <input type="text" id="deckTitle" placeholder="Untitled deck" value="Untitled deck">
        </div>
        <div class="cmdr-box" id="bcmdrBox" hidden></div>
        <h3>Deck list</h3>
        <div class="count" id="bcount">0 cards</div>
        <div class="mix" id="bmix"></div>
        <button class="btn danger" id="removeBad" type="button" hidden></button>
        <details id="blistWrap">
          <summary id="blistSum">Card list</summary>
          <div id="bdecklist"></div>
        </details>
        <div id="bbasics"></div>
        <div class="deck-actions">
          <button class="btn primary" id="suggestBtn" type="button">Suggest cards</button>
          <button class="btn" id="starterBtn" type="button">Add a starter base</button>
        </div>
        <div class="deck-actions">
          <button class="btn primary" id="saveDeck" type="button">Save</button>
          <button class="btn" id="shareDeck" type="button">Share</button>
          <button class="btn" id="exportDeck" type="button">Copy list</button>
          <button class="btn" id="excelDeck" type="button">Export for Excel</button>
          <button class="btn danger" id="clearDeck" type="button">Clear</button>
        </div>
        <p class="pr-sub" id="bsaveHint"></p>
        <div class="saved-list" id="savedList"></div>
      </div>
    </div>
  </section>

  <section id="view-prices" hidden>
    <div class="deck-head">
      <h2>Prices</h2>
      <p id="prBlurb"></p>
    </div>
    <div id="prChart"></div>
    <div id="prBody"></div>
  </section>

  <section id="view-check" hidden>
    <div class="deck-head">
      <h2>Do I own this?</h2>
      <p>Paste a decklist from Arena, Moxfield, Archidekt or anywhere (one card per line, like <i>4 Lightning Bolt</i>).
         You'll see what you own and where it is, and what's missing with prices. Arena-only cards and basic lands are set aside.</p>
    </div>
    <textarea id="ckIn" rows="9" placeholder="Deck&#10;1 Sol Ring (CMM) 464&#10;4 Llanowar Elves&#10;..."></textarea>
    <div class="deck-actions">
      <button class="btn primary" id="ckGo" type="button">Check</button>
      <button class="btn" id="ckClear" type="button">Clear</button>
    </div>
    <div id="ckOut"></div>
  </section>

  <section id="view-wants" hidden>
    <div class="deck-head">
      <h2>Want list</h2>
      <p id="wBlurb"></p>
    </div>
    <div class="pend-tools" id="wTools" hidden>
      <select id="wSort" title="Sort the want list">
        <option value="name">Sort: name, A to Z</option>
        <option value="high">Sort: price, high to low</option>
        <option value="low">Sort: price, low to high</option>
      </select>
      <label class="bk-toggle"><input type="checkbox" id="wColor"> Sort by color</label>
    </div>
    <div id="wBody"></div>
  </section>

  <section id="view-news" hidden>
    <div class="deck-head">
      <h2>What's new</h2>
      <p id="nBlurb"></p>
    </div>
    <div id="nBody"></div>
  </section>

  <section id="view-putaway" hidden>
    <div class="deck-head">
      <h2>Put away</h2>
      <p id="paBlurb"></p>
    </div>
    <div id="paBody"></div>
  </section>

  <section id="view-binder" hidden>
    <div class="deck-head">
      <h2>Chocobo Binder</h2>
      <p id="bkBlurb"></p>
    </div>
    <div id="bkBody"></div>
  </section>

</main>

<div id="bbar" hidden>
  <span id="bbarN">0 cards</span>
  <button class="btn" type="button" id="bbarSuggest">Suggest</button>
  <button class="btn primary" type="button" id="bbarDeck">Deck &rarr;</button>
</div>
<img id="hoverCard" alt="" hidden>
<dialog id="prints">
  <button class="close" id="closePrints" aria-label="Close">&times;</button>
  <div class="pp-head"><button class="link-btn pp-back" type="button" id="ppBack" style="display:none">&larr; Back to cards</button><h2 id="ppTitle"></h2><p class="pr-sub" id="ppNote"></p>
    <button class="btn primary" type="button" id="ppDone">Done</button></div>
  <div class="grid small" id="ppGrid"></div>
</dialog>
<dialog id="detail">
  <button class="close" id="closeDetail" aria-label="Close">&times;</button>
  <div class="sheet" id="sheet"></div>
</dialog>

<script>
const CARDS = __DATA__;
const DECKS = __DECKS__;
const BINDER = __BINDER__;
const DISPLAY = __DISPLAY__;     // cards in the display windows on the box fronts (putaway_state.json)
const SECTION_ORDER = __SECTION_ORDER__ || ['TRK','FRA','HOB','TMT','SPM','ECL','TLA','EOE','SOS','FIN','FDN'];
const WANTS = __WANTS__;         // Want List sheet
const PENDING = __PENDING__;     // Pending sheet: new cards waiting to be checked
const PUTAWAY = __PUTAWAY__;     // what to file / move since the last put-away (putaway.py)
const PROPOSALS = __PROPOSALS__; // proposals.json: suggested swaps to look over (nothing changes until he says)
(() => {   // flag the What's new button while a batch waits for a check
  const n = (PENDING || []).reduce((s, b) => s + b.cards.reduce((t, c) => t + (c.q || 0), 0), 0);
  const btn = document.querySelector('.mode[data-mode="news"]');
  if (n && btn) btn.textContent = `What's new (${n} to check)`;
})();
const BASIC_ART = __BASICS__;   // full-art foil basic land pictures for the deck builder
const STORE_KEY = 'mtgDeckBuilder_v1';

const PIPS = [["White","W"],["Blue","U"],["Black","B"],["Red","R"],["Green","G"],
              ["Multicolor","M"],["Multicolor Hybrid","H"],["Colorless","C"]];

const el = id => document.getElementById(id);
function esc(s) {
  return String(s ?? '').replace(/[&<>"']/g, m =>
    ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]));
}

/* ============================== mode switching ============================== */
const modeButtons = [...document.querySelectorAll('.mode')];
function rememberEdit(mode) {
  let sheet = null;
  try { sheet = deckEdit && deckEdit.sheet; } catch (e) { return; }      // the builder part of the page hasn't loaded yet
  try { if (mode === 'builder' && sheet) localStorage.setItem('deckEditing', sheet); else localStorage.removeItem('deckEditing'); } catch (e) {}
}
function setMode(mode) {
  document.body.dataset.mode = mode;
  rememberEdit(mode);
  modeButtons.forEach(b => b.classList.toggle('active', b.dataset.mode === mode));
  const act = modeButtons.find(b => b.dataset.mode === mode);
  if (act && act.scrollIntoView) act.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  el('collectionControls').hidden = mode !== 'collection';
  el('decksControls').hidden = mode !== 'decks';
  el('builderControls').hidden = mode !== 'builder';
  el('binderControls').hidden = mode !== 'binder';
  el('pricesControls').hidden = mode !== 'prices';
  el('view-prices').hidden = mode !== 'prices';
  el('view-wants').hidden = mode !== 'wants';
  el('view-check').hidden = mode !== 'check';
  el('view-news').hidden = mode !== 'news';
  el('view-collection').hidden = mode !== 'collection';
  el('view-decks').hidden = mode !== 'decks';
  el('view-builder').hidden = mode !== 'builder';
  el('view-binder').hidden = mode !== 'binder';
  el('view-putaway').hidden = mode !== 'putaway';
  if (mode === 'decks' && !decksBuilt) buildDeckPicker();
  if (mode === 'builder' && !builderBuilt) initBuilder();
  if (mode === 'binder' && !binderBuilt) initBinder();
  if (mode === 'prices' && !pricesBuilt) initPrices();
  if (mode === 'wants' && !wantsBuilt) initWants();
  if (mode === 'check' && !checkBuilt) initCheck();
  if (mode === 'news' && !newsBuilt) initNews();
  if (mode === 'putaway') initPutaway();
}
modeButtons.forEach(b => b.onclick = () => setMode(b.dataset.mode));
// keep the filter bar just under the sticky tab list
(() => { const bar = document.querySelector('.modebar'); if (!bar) return;
  const fit = () => document.documentElement.style.setProperty('--navh', bar.offsetHeight + 'px');
  fit(); window.addEventListener('resize', fit); })();

/* phones: filters fold away behind a "Filters" button */
document.querySelectorAll('.filters-btn').forEach(b => b.onclick = () => {
  const box = b.closest('.controls');
  box.classList.toggle('open');
  b.classList.toggle('primary', box.classList.contains('open'));
});
const canHover = window.matchMedia('(hover: hover)').matches;

/* ============================== shared card figure ============================== */
// cards in the Chocobo Binder get a gold border in the Collection tab
let _binderIdx = null;
function inBinder(c) {
  if (typeof BINDER === 'undefined' || !BINDER || !BINDER.cards) return false;
  if (!_binderIdx) {
    const norm = x => String(x).trim().replace(/^0+/, '').toLowerCase();
    const byName = {}, total = {};
    BINDER.cards.forEach(b => {
      const e = byName[b.n] || (byName[b.n] = { q: 0, keys: new Set() });
      e.q += b.q;
      String(b.cn || '').split(',').forEach(n => e.keys.add(String(b.s).toLowerCase() + ' ' + norm(n)));
    });
    CARDS.forEach(x => { total[x.n] = (total[x.n] || 0) + x.q; });
    _binderIdx = { byName, total, norm };
  }
  const e = _binderIdx.byName[c.n];
  if (!e) return false;
  // every copy of this card is in the binder (e.g. both printings share a pocket)
  if (_binderIdx.total[c.n] <= e.q) return true;
  return e.keys.has(String(c.s).toLowerCase() + ' ' + _binderIdx.norm(String(c.cn).split(',')[0]));
}
// deck view: where a card sits in the Chocobo Binder, by name (front face also matches)
let _spotIdx = null;
function binderSpot(name) {
  if (typeof BINDER === 'undefined' || !BINDER || !BINDER.pages) return null;
  const front = x => String(x).split(' // ')[0].trim().toLowerCase();
  if (!_spotIdx) {
    _spotIdx = {};
    BINDER.pages.forEach(pg => pg.s.forEach((i, k) => {
      if (i < 0) return;
      const b = BINDER.cards[i], key = front(b.n);
      if (!_spotIdx[key]) _spotIdx[key] = { pg: pg.pg, pk: k + 1, q: b.q };
    }));
  }
  return _spotIdx[front(name)] || null;
}
// sharper art: Scryfall 'large' scans for high-density screens
function hiRes(u) {
  return String(u || '').replace('/normal/', '/large/').replace('/small/', '/large/').replace(/version=(normal|small)/, 'version=large');
}
function cardFigure(c, { qtyBadge = true, onClick, small = false, binderMark = false, binderSpotMark = false } = {}) {
  const fig = document.createElement('figure');
  fig.className = 'card'; fig.tabIndex = 0;
  if (binderMark && inBinder(c)) { fig.classList.add('in-binder'); fig.title = c.n + ' \u2014 in the Chocobo Binder'; }
  const spot = binderSpotMark ? binderSpot(c.n) : null;
  if (spot) { fig.classList.add('in-binder'); fig.title = `${c.n} \u2014 in the Chocobo Binder, page ${spot.pg} pocket ${spot.pk}`; }
  const src = c.i || c.th;
  fig.innerHTML = `
    ${small ? '' : `<span class="nm-top" title="${esc(c.n)}">${esc(c.n)}</span>`}
    <div class="fwrap"><div class="frame">
      ${src ? `<img loading="lazy" decoding="async" alt="${esc(c.n)}" src="${esc(src)}"
                    srcset="${esc(src)} 488w, ${esc(hiRes(src))} 672w" sizes="(max-width: 640px) 46vw, 260px">`
            : `<div class="noimg">${esc(c.n)}<br><small>no image on file</small></div>`}
    </div>${(qtyBadge && c.q > 1) ? `<span class="qty">${c.q}&times;</span>` : ''}</div>
    ${small ? '' : `<figcaption class="meta">
      <span class="sub">${esc(c.s)} &middot; #${esc(c.cn)} &middot; ${esc(c.r)}${c.p ? ' &middot; $' + c.p.toFixed(2) : ''}</span>
      ${spot ? `<span class="bspot">\u2605 Binder p.${spot.pg} #${spot.pk}</span>` : ''}
    </figcaption>`}`;
  if (c.fo) {   // foil copies: rainbow shine and a FOIL tag, like the binder ("1 FOIL" when only some copies are)
    fig.classList.add('foil-art');
    const t = document.createElement('span'); t.className = 'bk-foil';
    t.textContent = (c.q > 1 && c.fo < c.q) ? c.fo + ' FOIL' : 'FOIL';
    fig.querySelector('.fwrap').append(t);
  }
  // computer: hovering a card shows it large next to the pointer
  if (canHover && src) {
    const fr = fig.querySelector('.frame');
    fr.onmouseenter = e => showHover(c, e);
    fr.onmousemove = moveHover;
    fr.onmouseleave = hideHover;
  }
  if (onClick) {
    fig.onclick = e => { hideHover(); onClick(e); };
    fig.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); onClick(); } };
  }
  return fig;
}

const dlg = el('detail');
// copies you own: of this printing, and of the card overall with its other printings
function copiesText(c) {
  const nm = frontLc(c.n);
  const rows = CARDS.filter(x => frontLc(x.n) === nm);
  if (!rows.length) return String(c.q);
  const total = rows.reduce((t, x) => t + x.q, 0);
  const set = String(c.s || '').split(',')[0].trim().toUpperCase(), num = String(c.cn || '').split(',')[0].trim();
  const has = x => rowPrints(x).some(([ps, pn]) => ps === set && pn === num);
  const mine = rows.filter(has), others = rows.filter(x => !has(x));
  const here = mine.reduce((t, x) => t + x.q, 0);
  // a merged row holds several printings with one shared count
  const otherList = [...new Set(rows.flatMap(x => rowPrints(x)).filter(([ps, pn]) => !(ps === set && pn === num)).map(([ps, pn]) => `${ps} #${pn}`))];
  if (!otherList.length) return `${total}`;
  if (mine.some(x => rowPrints(x).length > 1)) {
    const merged = mine.filter(x => rowPrints(x).length > 1);
    const mq = merged.reduce((t, x) => t + x.q, 0);
    return `<b>${total}</b> in all <span class="pr-sub">(${mq} between ${esc(rowPrints(merged[0]).map(([a, b]) => a + ' #' + b).join(' and '))}${others.length ? ', plus ' + esc(others.flatMap(x => rowPrints(x)).map(([a, b]) => a + ' #' + b).join(', ')) : ''})</span>`;
  }
  return `${here || 0} of this printing &middot; <b>${total}</b> in all <span class="pr-sub">(also ${esc(otherList.join(', '))})</span>`;
}
const backImg = c => c && c.bk && /\/front\//.test(c.i || '') ? c.i.replace('/front/', '/back/') : '';
// small corner button on deck builder cards, where tapping the picture adds the card
function addZoom(fig, c) {
  const b = document.createElement('button'); b.type = 'button'; b.className = 'zoom-btn';
  const two = !!backImg(c);
  b.setAttribute('aria-label', two ? `See both sides of ${c.n}` : `See ${c.n} up close`);
  b.title = two ? 'See both sides' : 'See it up close';
  b.innerHTML = '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" aria-hidden="true"><circle cx="10.5" cy="10.5" r="6.5"/><path d="M15.5 15.5 21 21"/></svg>' + (two ? '<span>2 sides</span>' : '');
  b.onkeydown = e => e.stopPropagation();
  b.onclick = e => {
    e.stopPropagation(); hideHover();
    const q = currentDeck[c.n] || 0;
    const acts = pickingCmdr ? [['Make it the commander', () => setCommander(c), 'primary']] : [
      ...(q < capFor(c) ? [[q ? 'Add another' : 'Add to deck', () => changeQty(c.n, 1), 'primary']] : []),
      ...(q ? [['Take out of deck', () => changeQty(c.n, -1), 'danger']] : [])];
    openDetail(c, { actions: acts });
  };
  fig.querySelector('.fwrap').append(b);
}
function openDetail(c, opts) {
  const back = backImg(c);
  el('sheet').innerHTML = `
    <div>${c.i ? `<img alt="${esc(c.n)}" id="sheetImg" src="${esc(c.i)}"${back ? ' class="two-sided"' : ''}>` : ''}
      ${back ? '<button class="btn primary turn-btn" type="button" id="turnCard">Turn over</button>' : ''}</div>
    <div>
      <h2>${esc(c.n)}</h2>
      <p class="sub">${esc(c.t || '')}</p>
      <dl>
        <dt>Mana</dt><dd>${esc(c.m || '—')}${/\bLand\b/.test(c.t || '') && !c.m ? '' : ` &middot; mana value ${manaValue(c)}`}</dd>
        <dt>Printing</dt><dd>${esc(c.s)} #${esc(c.cn)} &middot; ${esc(c.r)}</dd>
        <dt>Copies</dt><dd>${copiesText(c)}</dd>
        <dt>Price</dt><dd>${c.p ? '$' + c.p.toFixed(2) + ' each' : 'not listed'}</dd>
        ${c.fo ? `<dt>Foil</dt><dd>${c.fo === c.q ? (c.q > 1 ? 'all ' + c.q + ' copies' : 'yes') : c.fo + ' of ' + c.q + ' copies'}</dd>` : ''}
        ${c.dk && c.dk.length ? `<dt>In decks</dt><dd>${esc(c.dk.join(', '))}${c.sh ? ` \u2014 ${c.q === 1 ? 'one copy' : c.q + ' copies'}, shared` : (c.dk.length > 1 ? ' \u2014 a separate copy in each' : '')}${c.st ? ` (${c.st} still in the binder)` : ''}</dd>` : ''}
        <dt>Legal in</dt><dd>${[c.std && 'Standard', c.mod && 'Modern'].filter(Boolean).join(', ') || 'neither Standard nor Modern'}</dd>
      </dl>
      <div id="sheetActs"></div>
      ${whereIs(c)}
      ${c.o ? `<div class="rules">${esc(c.o)}</div>` : ''}
    </div>`;
  if (back) {
    const im = el('sheetImg'), names = String(c.n).split(' // ');
    let onBack = false;
    const turn = () => {
      onBack = !onBack;
      im.src = onBack ? back : c.i; im.alt = onBack ? (names[1] || c.n + ' (back)') : names[0];
      el('turnCard').textContent = onBack ? 'Show the front' : 'Turn over';
    };
    im.onclick = el('turnCard').onclick = turn;
    new Image().src = back;      // ready before you turn it
  }
  if (opts && opts.actions) {
    const box = el('sheetActs'); box.className = 'deck-actions sheet-acts';
    opts.actions.forEach(([label, fn, cls]) => {
      const b = document.createElement('button'); b.type = 'button'; b.className = 'btn ' + (cls || ''); b.textContent = label;
      b.onclick = () => { dlg.close(); fn(); };
      box.append(b);
    });
  }
  dlg.showModal();
}
el('closeDetail').onclick = () => dlg.close();

/* ---- where a card physically is: binder pocket, box section, decks ---- */
function deckKind(d) {
  const src = String((d.info || {}).Source || '').toLowerCase();
  return src.startsWith('purchased precon') ? 'precon' : (src.startsWith('built from owned') ? 'built deck' : '');
}
const SECTION_NAME = { Other: 'Other sets', Casual: 'Casual', Lands: 'Lands', Colorless: 'Colorless', TRK: 'Star Trek' };
function whereIs(c) {
  const front = x => String(x || '').split(' // ')[0].trim().toLowerCase();
  const name = front(c.n), lines = [];
  const owned = CARDS.filter(x => front(x.n) === name);
  if (!owned.length) return '';
  const total = owned.reduce((s, x) => s + x.q, 0);
  // binder pockets
  const pockets = [];
  if (BINDER && BINDER.pages) BINDER.pages.forEach(pg => pg.s.forEach((i, k) => {
    if (i >= 0 && front(BINDER.cards[i].n) === name) pockets.push({ pg: pg.pg, pk: k + 1, q: BINDER.cards[i].q, s: BINDER.cards[i].s, dk: BINDER.cards[i].dk || [] });
  }));
  // a pocket whose card was taken out for a built deck
  pockets.forEach(p => { p.out = Math.min(p.q, p.dk.length); });
  const inBinder = pockets.reduce((s, p) => s + p.q - p.out, 0);
  pockets.forEach(p => lines.push(`<div><b>Chocobo Binder</b> page ${p.pg}, pocket ${p.pk}`
    + (p.out >= p.q ? ` <span class="pr-sub">(its card is out, in ${esc(p.dk.join(' & '))})</span>`
       : `${p.q - p.out > 1 ? ` (${p.q - p.out} copies)` : ''}${p.out ? ` <span class="pr-sub">(${p.out} out, in ${esc(p.dk.join(' & '))})</span>` : ''}`) + `</div>`));
  // decks that physically exist: built decks (Jodah, Najeela, Arahbo...) and precons. A built deck's
  // 'Pulled from' says where its copy came from; a precon only shows if it still holds a copy.
  const decks = [];
  let inDecks = 0;
  const base = x => String(x.pulled || '').split(' · ')[0].trim();
  const prKey = x => String(x.s || '').split(',')[0].trim().toUpperCase() + ' ' + String(x.cn || '').split(',')[0].trim();
  const built = [], precon = [];
  DECKS.forEach(d => {
    const kind = deckKind(d);
    if (!kind) return;
    const es = [...(d.main || []), ...(d.side || [])].filter(x => front(x.n) === name);
    const n = es.reduce((s, x) => s + (x.q || 1), 0);
    if (!n) return;
    (kind === 'precon' ? precon : built).push({ d, es, n });
  });
  const preconNames = new Set(precon.map(p => p.d.sheet));
  // copies held by built decks: a copy shared by several decks counts once (one per printing)
  const perPrint = {};
  built.forEach(b => b.es.forEach(x => { const k = prKey(x); perPrint[k] = (perPrint[k] || 0) + (x.q || 1); }));
  const ownedOf = k => { const [ps, pn] = k.split(' ');
    return owned.filter(x => rowPrints(x).some(([a, b]) => a === ps && b === pn)).reduce((t, x) => t + x.q, 0); };
  // more decks than copies of a printing = a shared copy, so cap at what you own
  Object.keys(perPrint).forEach(k => { const o = ownedOf(k); if (o) perPrint[k] = Math.min(perPrint[k], o); });
  const builtCopies = Object.values(perPrint).reduce((s, q) => s + q, 0);
  // what each precon still holds: its copies minus the ones a built deck says it took from it
  const taken = {};
  const takenFrom = {};      // printing -> precon a built deck took it from
  built.forEach(b => b.es.forEach(x => { const o = base(x); if (preconNames.has(o)) { takenFrom[prKey(x)] = o; } }));
  Object.entries(takenFrom).forEach(([k, o]) => { taken[o] = (taken[o] || 0) + (perPrint[k] || 1); });
  precon.forEach(p => { p.left = Math.max(0, p.n - (taken[p.d.sheet] || 0)); });
  // older built decks may not say where a copy came from: if the copies don't add up, it came out of a
  // precon that has that printing
  let over = precon.reduce((s, p) => s + p.left, 0) + builtCopies - total;
  if (over > 0) {
    const wanted = new Set(Object.keys(perPrint).filter(k => !takenFrom[k]));
    [...precon].sort((a, b) => (b.es.some(x => wanted.has(prKey(x))) ? 1 : 0) - (a.es.some(x => wanted.has(prKey(x))) ? 1 : 0))
      .forEach(p => { const t = Math.min(over, p.left); p.left -= t; over -= t; });
  }
  built.forEach(b => {
    const origins = [...new Set(b.es.map(base).filter(o => o && !/^SHARED/i.test(o)))];
    const from = origins.length ? ' · from ' + origins.map(o => preconNames.has(o) ? o + ' precon' : o).join(', ') : '';
    const shared = b.es.some(x => /SHARED/i.test(String(x.pulled || '')));
    inDecks += b.n;
    decks.push(`${esc(b.d.sheet)} <span class="pr-sub">(built deck${b.n > 1 ? ', ' + b.n + ' copies' : ''}${shared ? ', shared' : ''}${esc(from)})</span>`);
  });
  precon.forEach(p => {
    if (!p.left) return;
    inDecks += p.left;
    decks.push(`${esc(p.d.sheet)} <span class="pr-sub">(precon${p.left > 1 ? ', ' + p.left + ' copies' : ''})</span>`);
  });
  // a shared copy is in several decks but is one card
  inDecks = Math.min(inDecks, builtCopies + precon.reduce((s, p) => s + p.left, 0));
  if (decks.length) lines.push(`<div><b>Decks</b> ${decks.join(' &middot; ')}</div>`);
  // box sections for the rest
  const secs = [...new Set(owned.flatMap(x => x.ph || []))].map(x => SECTION_NAME[x] || x);
  // what's left after the binder and the decks is in the box (a copy shared by two decks counts once per deck, so clamp)
  const shown = Math.min(owned.filter(x => rowPrints(x).some(([a, b]) => DISPLAY.includes(a + ' ' + b))).length, Math.max(0, total - inBinder - inDecks));
  if (shown) lines.push('<div><b>On display</b> in a window on the front of a box</div>');
  const inBox = Math.max(0, total - inBinder - inDecks - shown);
  if (secs.length && inBox) lines.push(`<div><b>Box</b> ${esc(secs.join(', '))} section${secs.length > 1 ? 's' : ''}${inBox < total ? ` (${inBox} cop${inBox === 1 ? 'y' : 'ies'})` : ''}</div>`);
  return `<div class="loc"><div class="pr-sub">Where it is &middot; ${total} cop${total === 1 ? 'y' : 'ies'} owned</div>${lines.join('')}</div>`;
}
dlg.onclick = e => { if (e.target === dlg) dlg.close(); };

/* ---- change log (changes.json, written by the website build) ---- */
let CHANGES = null, RECENT = null;
function loadChanges() {
  if (CHANGES) return Promise.resolve(CHANGES);
  return fetch('changes.json', { cache: 'no-cache' }).then(r => r.ok ? r.json() : null).catch(() => null).then(j => {
    CHANGES = j || { entries: [] };
    RECENT = {};
    // newest addition date per card name
    CHANGES.entries.forEach(e => (e.added || []).forEach(a => { if (!RECENT[a[0]] || RECENT[a[0]] < e.date) RECENT[a[0]] = e.date; }));
    return CHANGES;
  });
}

/* ============================== collection view ============================== */
const grid = el('grid');
const state = { q:'', colors:new Set(), ctype:'', rarity:'', format:'', set:'', phys:'', sort:'color' };
let view = [], drawn = 0;
const PAGE_SIZE = 60;

const pipWrap = el('pips');
PIPS.forEach(([name, letter]) => {
  const b = document.createElement('button');
  b.className = 'pip'; b.type = 'button';
  b.dataset.c = name; b.setAttribute('aria-pressed', 'false'); b.title = name;
  b.innerHTML = `<span>${letter}</span>`;
  b.onclick = () => {
    state.colors.has(name) ? state.colors.delete(name) : state.colors.add(name);
    b.setAttribute('aria-pressed', state.colors.has(name));
    apply();
  };
  pipWrap.appendChild(b);
});

const fillSelect = (sel, values) => values.forEach(v => {
  const o = document.createElement('option'); o.value = v; o.textContent = v; sel.appendChild(o);
});
// rarities in the order Common, Uncommon, Rare, Mythic, then anything else (Special, Bonus...)
const RARITY_ORDER = ['Common', 'Uncommon', 'Rare', 'Mythic'];
const byRarity = (a, b) => {
  const ia = RARITY_ORDER.indexOf(a), ib = RARITY_ORDER.indexOf(b);
  return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib) || a.localeCompare(b);
};
fillSelect(el('rarity'), [...new Set(CARDS.map(c => c.r))].filter(Boolean).sort(byRarity));
fillSelect(el('set'),    [...new Set(CARDS.map(c => c.s))].filter(Boolean).sort());
fillSelect(el('phys'),   [...SECTION_ORDER, 'Other', 'Lands', 'Colorless']);
[...el('phys').options].forEach(o => { if (o.value === 'MSH') o.textContent = 'Marvel (MSH / MSC / MAR)'; });

/* ---- smart search ----
   - every word must match somewhere (name, type line or rules text), in any order
   - plurals match singulars: "tokens" finds "token", "enchantments" finds "Enchantment"
   - "quoted phrases" match exactly
   - field prefixes: t:aura (type line), o:flying (rules text), n:yuna (name)
   - a leading minus excludes: -creature, - lands (card types go by the type line)
   - mana: "add white mana", "add any color"                                              */
// iPhones type curly quotes; card names and rules text use straight ones
const straight = x => String(x || '').replace(/[\u2018\u2019\u02BC]/g, "'").replace(/[\u201C\u201D]/g, '"');
function parseQuery(raw) {
  const terms = [];
  // plain-word mana: "add green" finds Add {G}, "add any" finds "add one mana of any color", "tap for mana" finds {T}: Add
  const SYM = { white: 'w', blue: 'u', black: 'b', red: 'r', green: 'g', colorless: 'c', colourless: 'c' };
  raw = straight(raw)
    .replace(/(^|\s)[-\u2013\u2014]\s*(?=\S)/g, '$1-')        // "- lands" is the same as "-lands"
    .replace(/(?<!")\badd\s+(white|blue|black|red|green|colorless|colourless)\b(\s+mana\b)?/gi, (m, c) => `"add {${SYM[c.toLowerCase()]}}"`)
    .replace(/(?<!")\badd\s+\{([wubrgc])\}/gi, (m, c) => `"add {${c.toLowerCase()}}"`)
    .replace(/(?<!")\badd\s+any\b(\s+(colou?r|mana)\b)*/gi, '"add one mana of any"')
    .replace(/(?<!")\btap for mana\b/gi, '"{t}: add"');
  const re = /(-?)(?:(t|o|n):)?(?:"([^"]+)"|(\S+))/gi;
  let m;
  while ((m = re.exec(raw || '')) !== null) {
    const text = (m[3] || m[4] || '').toLowerCase();
    if (!text) continue;
    const neg = m[1] === '-';
    let field = (m[2] || '').toLowerCase();
    // leaving out a card type ("-lands") goes by the type line, so cards that only mention lands still show
    if (neg && !field && !m[3] && /^(creature|enchantment|aura|artifact|equipment|instant|land|planeswalker|saga|vehicle|battle)s?$|^sorcer(y|ies)$/.test(text)) field = 't';
    // "add {w}" also finds "Add {B} or {W}"
    const mana = m[3] && !field && text.match(/^add \{([wubrgc])\}$/);
    terms.push({ neg, field, text, phrase: !!m[3], re: mana ? new RegExp(`\\badd [^.\\n]*\\{(${mana[1]}|${mana[1]}/.|./${mana[1]})\\}`) : null });
  }
  return terms;
}
// renamed keywords: old wording still finds the new Oracle text (and vice versa)
const SYNONYMS = [['totem armor', 'umbra armor'], ['totem', 'umbra armor']];
function synonymsOf(word) {
  const v = [word];
  SYNONYMS.forEach(([a, b]) => {
    if (word.includes(a)) v.push(word.replace(a, b));
    else if (word.includes(b)) v.push(word.replace(b, a));
  });
  return v;
}
function variants(word) {
  const v = synonymsOf(word);
  if (word.length > 3 && word.endsWith('ies')) v.push(word.slice(0, -3) + 'y');
  if (word.length > 3 && word.endsWith('es'))  v.push(word.slice(0, -2));
  if (word.length > 2 && word.endsWith('s'))   v.push(word.slice(0, -1));
  return v;
}
function haystack(c, field) {
  if (field === 't') return (c.t || '').toLowerCase();
  if (field === 'o') return (c.o || '').toLowerCase();
  if (field === 'n') return c.n.toLowerCase();
  return (c.n + '\n' + (c.t || '') + '\n' + (c.o || '')).toLowerCase();
}
function printKeys(c) {
  if (!c._pk) {
    const s = new Set();
    String(c.cn || '').split(',').forEach(n => s.add(n.trim().replace(/^0+/, '').toLowerCase()));
    s.add((c.s || '').toLowerCase());
    (c.sk || []).forEach(k => k.split(' ').forEach(x => s.add(x)));
    c._pk = s;
  }
  return c._pk;
}
function matches(c, terms) {
  for (const term of terms) {
    const hay = haystack(c, term.field);
    const alts = term.phrase ? synonymsOf(term.text) : variants(term.text);
    let hit = term.re ? term.re.test(hay) : alts.some(v => hay.includes(v));
    // set code / collector number search; also finds other printings of the same card (FRA 277 shows FRA 318)
    if (!hit && !term.field && !term.phrase && printKeys(c).has(term.text.replace(/^0+/, ''))) hit = true;
    if (term.neg ? hit : !hit) return false;
  }
  return true;
}
const TYPE_WORDS = ['Creature','Enchantment','Aura','Artifact','Equipment','Instant','Sorcery',
                    'Land','Planeswalker','Saga','Legendary','Vehicle','Battle'];
function typeOptions(sel) {
  TYPE_WORDS.filter(w => CARDS.some(c => (c.t || '').includes(w)))
            .forEach(w => { const o = document.createElement('option'); o.value = w; o.textContent = w; sel.appendChild(o); });
}
typeOptions(el('ctype'));

/* mana value: Scryfall's number when the card matched, otherwise worked out from
   the mana cost ({3}{G}{G} = 5, {X} = 0, hybrid / Phyrexian = 1; front face only) */
function manaValue(c) {
  if (c._mv === undefined) {
    if (typeof c.mv === 'number') c._mv = c.mv;
    else {
      const front = String(c.m || '').split('//')[0];
      c._mv = (front.match(/\{[^}]+\}/g) || []).reduce((sum, sym) => {
        const s = sym.slice(1, -1).toUpperCase();
        if (/^\d+$/.test(s)) return sum + parseInt(s, 10);
        if (s === 'X' || s === 'Y' || s === 'Z') return sum;
        const two = s.match(/^2\//);   // {2/W} counts as 2
        return sum + (two ? 2 : 1);
      }, 0);
    }
  }
  return c._mv;
}
const isLand = c => /\bLand\b/.test(c.t || '') && !/\/\//.test(c.t || '') ? 1 : 0;

function apply() {
  const terms = parseQuery(state.q);
  view = CARDS.filter(c => {
    if (state.colors.size && !state.colors.has(c.c)) return false;
    if (state.rarity && c.r !== state.rarity) return false;
    if (state.set && c.s !== state.set) return false;
    if (state.phys && !(c.ph || []).includes(state.phys)) return false;
    if (state.format === 'std' && !c.std) return false;
    if (state.format === 'mod' && !c.mod) return false;
    if (state.ctype && !(c.t || '').includes(state.ctype)) return false;
    if (terms.length && !matches(c, terms)) return false;
    return true;
  });

  const cmp = {
    name:  (a,b) => a.n.localeCompare(b.n),
    price: (a,b) => (b.p ?? -1) - (a.p ?? -1),
    qty:   (a,b) => b.q - a.q || a.n.localeCompare(b.n),
    set:   (a,b) => a.s.localeCompare(b.s) || a.n.localeCompare(b.n),
    // lands go last; ties keep the colour-then-name order
    mv:     (a,b) => isLand(a) - isLand(b) || manaValue(a) - manaValue(b),
    mvdesc: (a,b) => isLand(a) - isLand(b) || manaValue(b) - manaValue(a),
    recent: (a,b) => (RECENT[b.n] || '').localeCompare(RECENT[a.n] || ''),
    color: null,
  }[state.sort];
  if (state.sort === 'recent' && RECENT === null) { loadChanges().then(apply); RECENT = {}; }
  if (cmp) view.sort(cmp);

  el('shown').textContent  = view.length.toLocaleString();
  el('copies').textContent = view.reduce((s,c) => s + c.q, 0).toLocaleString();
  const worth = view.reduce((s,c) => s + (c.p || 0) * c.q, 0);
  el('value').textContent  = '$' + worth.toLocaleString(undefined, {maximumFractionDigits:0});
  el('empty').hidden = view.length > 0;

  grid.innerHTML = ''; drawn = 0;
  draw();
}

function draw() {
  const slice = view.slice(drawn, drawn + PAGE_SIZE);
  const frag = document.createDocumentFragment();
  slice.forEach(c => frag.appendChild(cardFigure(c, { onClick: () => openDetail(c), binderMark: true })));
  grid.appendChild(frag);
  drawn += slice.length;
}

new IntersectionObserver(entries => {
  if (entries[0].isIntersecting && drawn < view.length) draw();
}, { rootMargin: '600px' }).observe(el('sentinel'));

let t;
// the x in a search box: a tap on its right end clears the text and keeps the box ready to type in
const clearZone = e => {
  const i = e.target;
  return i && i.matches && i.matches('input[type=search]') && i.value && e.clientX > i.getBoundingClientRect().right - 42 ? i : null;
};
document.addEventListener('click', e => {
  const i = clearZone(e);
  if (!i) return;
  i.value = ''; i.style.cursor = '';
  i.dispatchEvent(new Event('input', { bubbles: true }));
  i.focus();
});
document.addEventListener('mousemove', e => {
  if (e.target.matches && e.target.matches('input[type=search]')) e.target.style.cursor = clearZone(e) ? 'pointer' : '';
});
el('q').oninput = e => { state.q = e.target.value; clearTimeout(t); t = setTimeout(apply, 140); };
['ctype','rarity','format','set','phys','sort'].forEach(id => el(id).onchange = e => { state[id] = e.target.value; apply(); });
el('reset').onclick = () => {
  state.q = ''; state.colors.clear(); state.ctype = state.rarity = state.format = state.set = state.phys = ''; state.sort = 'color';
  el('q').value = ''; ['ctype','rarity','format','set','phys'].forEach(id => el(id).value = '');
  el('sort').value = 'color';
  [...pipWrap.children].forEach(b => b.setAttribute('aria-pressed', 'false'));
  apply();
};
apply();

/* ============================== deck viewer ============================== */
let decksBuilt = false;
function buildDeckPicker() {
  decksBuilt = true;
  const picker = el('deckPicker');
  // the deck you looked at last goes first (remembered on this device)
  const keyOf = d => d.sheet + '|' + d.name;
  let last = null;
  try { last = localStorage.getItem('lastDeck'); } catch (e) {}
  const lastI = DECKS.findIndex(d => keyOf(d) === last);
  // most recently changed decks first (decks never changed keep the spreadsheet's tab order, after them)
  const order = DECKS.map((d, i) => i).sort((a, b) => (DECKS[b].upd || '').localeCompare(DECKS[a].upd || '') || a - b);
  if (lastI >= 0) { order.splice(order.indexOf(lastI), 1); order.unshift(lastI); }
  const fmtDay = iso => new Date(iso).toLocaleDateString(undefined, { month: 'short', day: 'numeric' });
  order.forEach(i => {
    const d = DECKS[i];
    const o = document.createElement('option');
    o.value = i; o.textContent = `${d.sheet} \u2014 ${d.name}${d.upd ? ' \u00b7 updated ' + fmtDay(d.upd) : ''}`;
    picker.appendChild(o);
  });
  picker.onchange = () => {
    const d = DECKS[picker.value];
    try { localStorage.setItem('lastDeck', keyOf(d)); } catch (e) {}
    renderDeck(d);
  };
  if (DECKS.length) { picker.value = order[0]; renderDeck(DECKS[order[0]]); }
  else el('deckBody').innerHTML = '<div class="empty"><b>No deck tabs found.</b></div>';
}

/* ---- editing a deck: changes are collected here, then saved through a GitHub issue ---- */
const DECK_EDITS = {};                    // sheet -> { out: {name: qty}, add: [{n, s, cn, c}] }
const editsFor = d => DECK_EDITS[d.sheet] || (DECK_EDITS[d.sheet] = { out: {}, add: [] });
const deckEditable = d => d && d.info && Object.keys(d.info).length > 0;   // flat-list deck tabs
function deckCommanderCI(d) {
  const names = String((d.info || {})['Commander(s)'] || '').replace(/\s*\([^)]*\)/g, '').split('/').map(x => x.trim().toLowerCase()).filter(Boolean);
  if (!names.length) return null;
  const ci = new Set();
  names.forEach(n => { const c = CARDS.find(x => x.n.toLowerCase() === n || frontLc(x.n) === n); if (c) [...String(c.ci || '')].forEach(x => ci.add(x)); });
  return [...ci].join('');
}
/* ---- deck-building rules you might be able to use (companions, partners, Backgrounds) ---- */
const PERM_RE = /\b(Artifact|Creature|Enchantment|Land|Planeswalker|Battle)\b/;
const frontCost = c => String(c.m || '').split(' // ')[0];
const ACTIVATED_RE = /(^|\n|\()[^\n"]*?\{[^}]+\}[^\n"]*?:|(^|\n)(Equip|Crew|Cycling|Ninjutsu|Level up|Reconfigure|Outlast|Monstrosity|Adapt|Unearth|Embalm|Eternalize|Station|Boast|Channel|Transmute|Scavenge|Fortify|Basic landcycling|Forestcycling|Plainscycling)\b/;
const isPerm = c => PERM_RE.test(frontType(c));
const isLandC = c => /\bLand\b/.test(frontType(c));
const CARD_TYPES = ['Artifact', 'Creature', 'Enchantment', 'Instant', 'Sorcery', 'Planeswalker', 'Battle', 'Kindred'];
// Ikoria companions (Lutri is banned in Commander). bad(card) = this card breaks the rule
const COMPANIONS = [
  { n: 'Gyruda, Doom of Depths', ci: 'BU', rule: 'only cards with even mana values', bad: c => manaValue(c) % 2 !== 0 },
  { n: 'Jegantha, the Wellspring', ci: 'R', rule: 'no card has more than one of the same mana symbol in its cost',
    bad: c => { const sy = frontCost(c).match(/\{[^}]+\}/g) || []; return new Set(sy).size !== sy.length; } },
  { n: 'Kaheera, the Orphanguard', ci: 'GW', rule: 'every creature card is a Cat, Elemental, Nightmare, Dinosaur or Beast',
    bad: c => /\bCreature\b/.test(frontType(c)) && !/\b(Cat|Elemental|Nightmare|Dinosaur|Beast)\b/.test(frontType(c)) && !/\bChangeling\b/.test(c.o || '') },
  { n: 'Keruga, the Macrosage', ci: 'GU', rule: 'only lands and cards with mana value 3 or more', bad: c => !isLandC(c) && manaValue(c) < 3 },
  { n: 'Lurrus of the Dream-Den', ci: 'BW', rule: 'every permanent card has mana value 2 or less', bad: c => isPerm(c) && manaValue(c) > 2 },
  { n: 'Obosh, the Preypiercer', ci: 'BR', rule: 'only lands and cards with odd mana values', bad: c => !isLandC(c) && manaValue(c) % 2 !== 1 },
  { n: 'Umori, the Collector', ci: 'BG', rule: 'every nonland card shares a card type', bad: null },
  { n: 'Yorion, Sky Nomad', ci: 'UW', rule: 'the deck has at least 20 more cards than the minimum (120 in Commander)', bad: null },
  { n: 'Zirda, the Dawnwaker', ci: 'RW', rule: 'every permanent card has an activated ability', bad: c => isPerm(c) && !ACTIVATED_RE.test(c.o || '') },
];
const ownedCard = name => CARDS.find(x => x.n.toLowerCase() === name.toLowerCase() || frontLc(x.n) === name.toLowerCase());
// what breaks a companion's rule in this starting deck: list of card names, or null if it can't be judged
function companionBreakers(comp, cards) {
  if (comp.n.startsWith('Yorion')) {
    const n = cards.reduce((s, c) => s + c.q, 0);
    return n >= 120 ? [] : Array(Math.min(120 - n, 99)).fill('(more cards)');
  }
  if (comp.n.startsWith('Umori')) {
    const nonland = cards.filter(c => !isLandC(c));
    let best = null, bestMiss = null;
    CARD_TYPES.forEach(t => { const miss = nonland.filter(c => !frontType(c).includes(t)); if (!bestMiss || miss.length < bestMiss.length) { best = t; bestMiss = miss; } });
    return bestMiss ? bestMiss.map(c => c.n) : [];
  }
  return cards.filter(c => c.t && comp.bad(c)).map(c => c.n);
}
function rulesHints(deck, cards, cmdNames, compName) {
  const items = [];
  if (!cmdNames.length) return null;
  const ci = deckCommanderCI(deck) || '';
  const inCI = x => [...String(x || '')].every(k => ci.includes(k));
  const front = x => frontLc(x);
  // companions
  COMPANIONS.forEach(comp => {
    if (!inCI(comp.ci) || cmdNames.includes(front(comp.n))) return;
    const own = ownedCard(comp.n);
    const isCurrent = compName && front(comp.n) === compName;
    const pool = cards.filter(c => front(c.n) !== front(comp.n));
    const br = companionBreakers(comp, pool);
    const uniq = [...new Set(br)];
    if (isCurrent) {
      if (uniq.length) items.push({ cls: 'warn', html: `<b>${esc(comp.n)}</b> is your companion, but ${uniq.length === 1 ? 'this card breaks' : 'these cards break'} its rule (${esc(comp.rule)}): ${uniq.map(esc).join(', ')}. Take ${uniq.length === 1 ? 'it' : 'them'} out or the companion isn't allowed.` });
      return;
    }
    if (!uniq.length) {
      items.push({ cls: 'good', comp: own ? comp.n : null, html: `<b>${esc(comp.n)}</b> could be your companion: your deck already meets its rule (${esc(comp.rule)}).`
        + (compName ? ' You can only have one companion, though.' : '')
        + (own ? ` You own it${cards.some(c => front(c.n) === front(comp.n)) ? ', and it’s in the 100 right now — as companion it comes out of the 100 and you pick another card' : ''}.` : ' You don’t own it yet.') });
    } else if (own && uniq.length <= 6 && !comp.n.startsWith('Yorion')) {
      items.push({ cls: 'near', comp: null, html: `<b>${esc(comp.n)}</b> (you own it) could be your companion if you take out ${uniq.length === 1 ? 'one card' : uniq.length + ' cards'} that break its rule (${esc(comp.rule)}): ${uniq.map(esc).join(', ')}.` });
    }
  });
  // second commander: Partner, Partner with, Partner—X, Friends forever, Choose a Background, Doctor's companion
  if (cmdNames.length === 1) {
    const cmd = ownedCard(cmdNames[0]) || cards.find(c => front(c.n) === cmdNames[0]);
    const o = String(cmd && cmd.o || '');
    const legal = x => x && x.cmd !== false && front(x.n) !== cmdNames[0];
    const list = (arr, why) => {
      const names = [...new Set(arr.filter(legal).map(x => x.n))];
      if (names.length) items.push({ cls: 'good', html: `<b>${esc(cmd.n)}</b> ${why}. From your collection: ${names.slice(0, 12).map(esc).join(', ')}${names.length > 12 ? ` and ${names.length - 12} more` : ''}. A second commander adds its colours to the deck.` });
    };
    let m;
    if (cmd && (m = o.match(/Partner with ([^\n(]+)/))) {
      const mate = ownedCard(m[1].trim());
      items.push({ cls: mate ? 'good' : 'near', html: `<b>${esc(cmd.n)}</b> has Partner with ${esc(m[1].trim())}, so they can be co-commanders.${mate ? ' You own it.' : ' You don’t own it yet.'}` });
    } else if (cmd && (m = o.match(/(^|\n)Partner—([^\n(]+)/))) {
      const grp = m[2].trim();
      list(CARDS.filter(x => new RegExp('(^|\\n)Partner\\u2014' + grp.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).test(x.o || '')), `has Partner—${esc(grp)}, so it can share command with another ${esc(grp)} partner`);
    } else if (cmd && /(^|\n)Partner(\s*\(|\s*$)/m.test(o)) {
      list(CARDS.filter(x => /(^|\n)Partner(\s*\(|\s*$)/m.test(x.o || '') && /Legendary/.test(frontType(x))), 'has Partner, so you can add a second commander that also has Partner');
    } else if (cmd && /Friends forever/.test(o)) {
      list(CARDS.filter(x => /Friends forever/.test(x.o || '')), 'has Friends forever, so you can add a second commander that also has it');
    } else if (cmd && /Choose a Background/.test(o)) {
      list(CARDS.filter(x => /\bBackground\b/.test(frontType(x))), 'can choose a Background as a second commander');
    } else if (cmd && /Doctor’s companion|Doctor's companion/.test(o)) {
      list(CARDS.filter(x => /Time Lord Doctor/.test(frontType(x))), 'is a Doctor’s companion, so a Time Lord Doctor can be your second commander');
    } else if (cmd && /Time Lord Doctor/.test(frontType(cmd))) {
      list(CARDS.filter(x => /Doctor.s companion/.test(x.o || '')), 'is a Time Lord Doctor, so a creature with Doctor’s companion can be your second commander');
    }
  }
  if (!items.length) return null;
  const box = document.createElement('div'); box.className = 'rules-panel';
  box.innerHTML = '<h3>Rules you could use</h3>';
  items.forEach(it => {
    const row = document.createElement('div'); row.className = 'rule-line ' + it.cls; row.innerHTML = it.html;
    if (it.comp && deckEditable(deck)) {
      const b = document.createElement('button'); b.type = 'button'; b.className = 'link-btn'; b.textContent = 'Make it the companion';
      b.onclick = () => { const own = ownedCard(it.comp); editsFor(deck).comp = { n: own.n, s: String(own.s || '').split(',')[0].trim(), cn: String(own.cn || '').split(',')[0].trim() }; renderDeck(deck); };
      row.append(' ', b);
    }
    box.append(row);
  });
  return box;
}
// a precon card that's been pulled into a built deck: greyed out, with where it went
function markTaken(deck, c, f) {
  if (deckKind(deck) !== 'precon' || isBasic(c.n)) return;     // basics aren't tracked, so they can't be counted
  const st = preconState(c.n)[deck.sheet];
  if (!st || st.left >= st.n) return;
  if (!st.left) f.classList.add('pick-used');
  const b = document.createElement('span'); b.className = 'pend-tag used';
  b.textContent = 'IN ' + st.takers.join(' \u00b7 ').toUpperCase() + (st.left ? ` (${st.n - st.left} of ${st.n})` : '');
  f.querySelector('.fwrap').append(b);
  f.title = `${c.n} \u2014 taken out for ${st.takers.join(' & ')}`;
}
/* ---- "Where it is" grouping for a deck: box (colour row -> rarity), binder (page order), precons ---- */
let DECK_GROUP = 'type';
try { DECK_GROUP = localStorage.getItem('deckGroup') || 'type'; } catch (e) {}
function deckGroupMode() { return DECK_GROUP; }
function setDeckGroupMode(v) { DECK_GROUP = v; try { localStorage.setItem('deckGroup', v); } catch (e) {} }
const BOX_ROWS = ['Red', 'Blue', 'Green', 'White', 'Black', 'Multicolor', 'Colorless', 'Lands', 'Casual'];
const PULL_RARITY = ['Mythic', 'Rare', 'Uncommon', 'Common', 'Special', 'Bonus'];
function pullGroups(cards) {
  const front = x => String(x || '').split(' // ')[0].trim().toLowerCase();
  const prSet = x => String(x.s || '').split(',')[0].trim().toUpperCase(), prNum = x => String(x.cn || '').split(',')[0].trim();
  // the owned row for this printing (colour and box section live there)
  const ownedRow = c => {
    const rows = CARDS.filter(x => front(x.n) === front(c.n));
    return rows.find(x => rowPrints(x).some(([a, b]) => a === prSet(c) && b === prNum(c))) || rows[0] || null;
  };
  const items = cards.map(c => {
    const base = String(c.pulled || '').split(' \u00b7 ')[0].replace(/\s*\(.*$/, '').replace(/\s+precon$/i, '').trim();
    const row = ownedRow(c);
    let where;
    if (c.noset || /^basic lands/i.test(base)) where = { grp: 'Basic lands', rank: [9, 0, 0, 0] };
    else if (/(^|\u00b7\s*)shared with/i.test(c.pulled || '')) {
      // a single copy shared with other built decks: it's in one of those deck boxes, wherever it first came from
      const who = String(c.pulled).replace(/^.*?shared with\s*/i, '').replace(/\s*\(.*$/, '');
      where = { grp: `In ${who} (shared copy)`, rank: [8, 0, 0, 0], tag: who };
    } else if (/^chocobo binder/i.test(base) || (!base && binderSpot(c.n))) {
      const sp = binderSpot(c.n);
      where = { grp: 'Chocobo Binder', rank: [6, sp ? sp.pg : 999, sp ? sp.pk : 0, 0], tag: sp ? `p.${sp.pg} #${sp.pk}` : 'Binder' };
    } else if (base && !/^(boxes|loose|box)$/i.test(base)) {
      where = { grp: `${base} precon`, rank: [7, 0, 0, 0], tag: '' };
    } else if (row && row.bx) {
      // the exact box / drawer spot worked out by putaway.py (same layout as the Put away tab)
      where = { grp: row.bx.g, rank: row.bx.k, tag: row.bx.t || '' };
    } else {
      const ph = (row && row.ph) || ['Other'];
      let rowName = ph.includes('Lands') ? 'Lands' : ph.includes('Colorless') ? 'Colorless' : ph.includes('Casual') ? 'Casual'
        : (/^multicolor/i.test((row && row.c) || '') ? 'Multicolor' : ((row && row.c) || 'Colorless'));
      if (!BOX_ROWS.includes(rowName)) rowName = 'Multicolor';
      const rowIdx = BOX_ROWS.indexOf(rowName);
      const rar = String(c.r || (row && row.r) || '').replace(/^\u2014$/, '') || 'Common';
      const ri = PULL_RARITY.indexOf(rar) < 0 ? 9 : PULL_RARITY.indexOf(rar);
      // the set section this copy sits in: its own set's section if the card files there, else Other
      const secs = ph.filter(x => SECTION_ORDER.includes(x) || x === 'Other');
      const own = { TLE: 'TLA', SOA: 'SOS', SOC: 'SOS' }[prSet(c)] || prSet(c);
      const sec = secs.includes(own) ? own : (secs.length === 1 ? secs[0] : (secs.find(x => x !== 'Other') || 'Other'));
      const secIdx = sec === 'Other' ? 99 : SECTION_ORDER.indexOf(sec);
      const secName = SECTION_NAME[sec] || sec;
      if (['Lands', 'Colorless', 'Casual'].includes(rowName))
        where = { grp: `Box \u00b7 ${rowName}`, rank: [0, rowIdx, 0, ri], tag: rar };
      else if (rar === 'Common')       // commons live apart from the rest, newest set first
        where = { grp: `Commons \u00b7 ${secName}`, rank: [1, secIdx, 0, rowIdx], tag: rowName === 'Multicolor' ? 'Multi' : rowName };
      else                             // a colour row, front section (newest set) to Other at the back
        where = { grp: `Box \u00b7 ${rowName} \u00b7 ${secName}`, rank: [0, rowIdx, secIdx, ri], tag: rar };
    }
    return { c, where };
  });
  items.sort((a, b) => {
    for (let i = 0; i < 4; i++) if (a.where.rank[i] !== b.where.rank[i]) return a.where.rank[i] - b.where.rank[i];
    return a.where.grp.localeCompare(b.where.grp) || String(a.where.sortSec || '').localeCompare(String(b.where.sortSec || ''))
      || String(a.c.n).localeCompare(String(b.c.n));
  });
  const groups = new Map(), tags = new Map();
  items.forEach(({ c, where }) => {
    if (!groups.has(where.grp)) groups.set(where.grp, []);
    groups.get(where.grp).push(c);
    if (where.tag) tags.set(c, where.tag);
  });
  return { groups, order: [...groups.keys()], tags };
}
function renderDeck(deck) {
  CURRENT_DECK = deck;
  el('deckName').textContent = deck.name;
  el('deckBlurb').textContent = deck.blurb || '';
  const infoKeys = Object.keys(deck.info || {});
  el('deckInfo').innerHTML = infoKeys
    .filter(k => k !== 'Name')
    .map(k => `<b>${esc(k)}:</b> ${esc(deck.info[k])}`)
    .join(' &middot; ');

  const body = el('deckBody');
  body.innerHTML = '';

  // commander(s) up top, next to the deck's description, instead of in the card sections
  const cmdNames = String((deck.info || {})['Commander(s)'] || '').replace(/\s*\([^)]*\)/g, '').split('/').map(x => x.trim().toLowerCase()).filter(Boolean);
  const isCmdr = c => cmdNames.includes(String(c.n).toLowerCase()) || cmdNames.includes(frontLc(c.n));
  const cbox = el('deckCmdr'); cbox.innerHTML = '';
  deck.main.filter(isCmdr).forEach(c => {
    const f = cardFigure(c, { qtyBadge: false, onClick: () => openDetail(c), binderSpotMark: true });
    const lbl = document.createElement('span'); lbl.className = 'lbl'; lbl.textContent = 'Commander';
    f.prepend(lbl);
    markTaken(deck, c, f);
    f.querySelector('.nm-top') && f.querySelector('.nm-top').remove();
    cbox.append(f);
  });
  // companion (Deck Info 'Companion', e.g. "Kaheera, the Orphanguard (MUL 47) - outside the 100"):
  // shown smaller beside the commander and never counted in the deck, even if it's still listed in the 100
  const edC = editsFor(deck);
  const compName = edC.comp ? frontLc(edC.comp.n) : String((deck.info || {}).Companion || '').split(/\s+\(|\s+[\u2014\u2013-]\s+/)[0].trim().toLowerCase();
  const isComp = c => !!compName && frontLc(c.n) === compName;
  if (compName) {
    const comp = deck.main.find(isComp) || CARDS.find(isComp);
    if (comp) {
      const f = cardFigure(comp, { qtyBadge: false, onClick: () => openDetail(comp), binderSpotMark: true });
      f.classList.add('companion');
      const lbl = document.createElement('span'); lbl.className = 'lbl'; lbl.textContent = 'Companion';
      f.prepend(lbl);
      f.querySelector('.nm-top') && f.querySelector('.nm-top').remove();
      cbox.append(f);
    }
  }
  el('deckTop').classList.toggle('no-cmdr', !cbox.children.length);

  let bySection = new Map();
  deck.main.filter(c => !isCmdr(c) && !isComp(c)).forEach(c => {
    const key = c.section || 'Other';
    if (!bySection.has(key)) bySection.set(key, []);
    bySection.get(key).push(c);
  });
  // lands always last
  let order = [...bySection.keys()].sort((a, b) => (/^lands?$/i.test(a) ? 1 : 0) - (/^lands?$/i.test(b) ? 1 : 0));
  // "Where it is": the same cards grouped the way you'd walk through your storage to pull them
  const groupMode = deckGroupMode();
  const locTag = new Map();
  if (groupMode === 'where') {
    const all = deck.main.filter(c => !isComp(c));
    const comp = compName ? (deck.main.find(isComp) || CARDS.find(isComp) || null) : null;
    if (comp) all.push(comp);
    const g = pullGroups(all);
    bySection = g.groups; order = g.order;
    g.tags.forEach((v, k) => locTag.set(k, v));
  }

  const editable = deckEditable(deck), ed = editsFor(deck);
  const outN = Object.values(ed.out).reduce((s, q) => s + q, 0), inN = ed.add.length + (ed.comp ? 1 : 0);
  const total = deck.main.filter(c => !isComp(c)).reduce((s, c) => s + c.q, 0);
  const compOut = Object.keys(ed.out).filter(n => isComp({ n })).reduce((t, n) => t + ed.out[n], 0);
  const now = total - (outN - compOut) + ed.add.length;
  // Commander decks are 100 cards counting the commander (the companion is extra)
  const target = cmdNames.length ? 100 : 0;
  const need = target ? target - now : 0;
  const h = document.createElement('p');
  h.className = 'deck-info';
  h.innerHTML = `<b>${now}</b>${target ? ` / ${target}` : ''} main deck cards${outN || inN ? ` <span class="pr-sub">(after your ${outN + inN} pending change${outN + inN === 1 ? '' : 's'})</span>` : ''}`
    + (need > 0 ? ` &middot; <span class="deck-need">pick ${need} more card${need === 1 ? '' : 's'}</span>` : need < 0 ? ` &middot; <span class="deck-need">${-need} card${need === -1 ? '' : 's'} too many</span>` : '')
    + (editable ? ' &middot; tap a card to replace or remove it' : ' &middot; <span class="pr-sub">this tab can\u2019t be edited here \u2014 ask Claude</span>');
  body.appendChild(h);

  if (editable) {
    const bar = document.createElement('div'); bar.className = 'deck-actions';
    const addB = document.createElement('button'); addB.type = 'button'; addB.className = 'btn'; addB.textContent = '+ Add a card';
    addB.onclick = () => openCardPicker(deck, null);
    if (deckKind(deck) !== 'precon') {
      const eb = document.createElement('button'); eb.type = 'button'; eb.className = 'btn primary'; eb.textContent = hasDraft(deck) ? 'Continue editing (unsaved changes)' : 'Edit in Build a deck';
      eb.title = 'Opens this deck in the builder; saving there updates this deck';
      eb.onclick = () => startDeckEdit(deck);
      bar.append(eb);
    }
    bar.append(addB);
    body.append(bar);
  }
  // physically putting a list-only Commander deck together (or taking a built one apart)
  if (editable && cmdNames.length && !outN && !inN && deckKind(deck) !== 'precon') {
    const isBuilt = deckKind(deck) === 'built deck';
    const bb = document.createElement('button'); bb.type = 'button'; bb.className = 'btn' + (isBuilt ? '' : ' primary');
    bb.textContent = isBuilt ? 'I took this deck apart' : 'I\u2019m putting this deck together';
    bb.title = isBuilt ? 'Its cards go back to the binder and boxes' : 'Marks its cards as out of the binder and boxes, like Jodah and Najeela';
    bb.onclick = () => {
      const msg = isBuilt ? `Mark ${deck.sheet} as taken apart? Its cards will show as back in the binder and boxes.`
                          : `Mark ${deck.sheet} as physically put together? Its cards will show as out of the binder and in this deck.`;
      if (!confirm(msg)) return;
      const body = `Changes to ${deck.sheet}:\n\n- built: ${isBuilt ? 'no' : 'yes'}\n`;
      window.open(`https://github.com/${REPO}/issues/new?title=${encodeURIComponent('Deck edit: ' + deck.sheet)}&body=${encodeURIComponent(body)}`, '_blank');
    };
    const bar = body.querySelector('.deck-actions') || body.appendChild(Object.assign(document.createElement('div'), { className: 'deck-actions' }));
    bar.append(bb);
  }
  if (outN || inN) body.append(pendingPanel(deck));
  // rules check on the deck as it would be after pending changes (commander included, companion excluded)
  const after = deck.main.filter(c => !ed.out[c.n]).concat(ed.add.map(a => Object.assign({}, a.c, { q: 1 })));
  const rh = rulesHints(deck, after, cmdNames, compName);
  if (rh) body.append(rh);

  const fig = c0 => {
    const art = (typeof BASIC_ART !== 'undefined' && c0.noset && isBasic(c0.n)) ? BASIC_ART[c0.n.replace(/^Snow-Covered /, '')] : null;
    const c = art ? Object.assign({}, c0, { i: art.i, th: art.th, s: art.s, cn: art.cn }) : c0;
    const out = ed.out[c.n] || 0;
    const actions = editable ? [
      ['Replace this card', () => openCardPicker(deck, c), 'primary'],
      ...(ownedPrintings(c.n).length > 1 ? [['Change printing', () => pickPrinting(deck, c, c, { swap: true })]] : []),
      [out ? 'Keep it (undo remove)' : 'Remove from deck', () => { if (out) delete ed.out[c.n]; else ed.out[c.n] = c.q; renderDeck(deck); }, out ? '' : 'danger'],
    ] : null;
    const f = cardFigure(c, { onClick: () => openDetail(c, { actions }), binderSpotMark: true });
    if (art) f.classList.add('foil-art');
    if (locTag.has(c0)) { const t = document.createElement('span'); t.className = 'pend-tag loc'; t.textContent = locTag.get(c0); f.querySelector('.fwrap').append(t); }
    markTaken(deck, c, f);
    if (out) { f.classList.add('pend-out'); const b = document.createElement('span'); b.className = 'pend-tag out'; b.textContent = 'OUT'; f.querySelector('.fwrap').append(b); }
    return f;
  };

  if (inN) {
    const title = document.createElement('h3'); title.className = 'section-title';
    title.textContent = `Adding (${inN})`;
    body.appendChild(title);
    const g = document.createElement('div'); g.className = 'grid small';
    ed.add.forEach((a, i) => {
      const f = cardFigure(Object.assign({}, a.c, { s: a.s, cn: a.cn, i: a.img || a.c.i, th: a.img || a.c.th, q: 1 }), {
        onClick: () => openDetail(a.c, { actions: [['Don\u2019t add it', () => { ed.add.splice(i, 1); renderDeck(deck); }, 'danger']] }) });
      const b = document.createElement('span'); b.className = 'pend-tag in'; b.textContent = 'IN'; f.querySelector('.fwrap').append(b);
      g.append(f);
    });
    body.appendChild(g);
  }

  // group by card type (default) or by where each card is, for pulling a deck together
  const gb = document.createElement('div'); gb.className = 'deck-group';
  gb.innerHTML = '<span class="pr-sub">Group by</span>';
  [['type', 'Card type'], ['where', 'Where it is (to pull cards)']].forEach(([v, lbl]) => {
    const b = document.createElement('button'); b.type = 'button'; b.className = 'btn' + (groupMode === v ? ' primary' : '');
    b.textContent = lbl; b.onclick = () => { setDeckGroupMode(v); renderDeck(deck); };
    gb.append(b);
  });
  body.appendChild(gb);
  if (groupMode === 'where') {
    const n = document.createElement('p'); n.className = 'pr-sub';
    n.textContent = 'In your storage order: Box 1 (Red, Blue, Green, White, Black columns, front to back by set section, newest set first and Other last); Box 2 (Multi/Hybrid, Colorless, Lands); the commons drawers; then the Chocobo Binder by page and the precons. Commander and companion included.';
    body.appendChild(n);
  }

  // search inside this deck (same search words as the collection: name, text, t:cat, o:vibranium ...)
  const dq = document.createElement('input');
  dq.type = 'search'; dq.className = 'deck-search'; dq.placeholder = 'Search this deck, e.g. vibranium, t:cat, o:token';
  dq.value = DECK_SEARCH[deck.sheet] || ''; dq.autocomplete = 'off';
  body.appendChild(dq);
  const dqNote = document.createElement('p'); dqNote.className = 'pr-sub deck-search-note'; body.appendChild(dqNote);
  const searchable = [];      // [section title, grid, [[figure, card], ...]]
  order.forEach(section => {
    const cards = bySection.get(section);
    const title = document.createElement('h3');
    title.className = 'section-title';
    title.textContent = `${section} (${cards.reduce((s,c)=>s+c.q,0)})`;
    body.appendChild(title);
    const g = document.createElement('div');
    g.className = 'grid small';
    const figs = cards.map(c => { const f = fig(c); g.appendChild(f); return [f, c]; });
    body.appendChild(g);
    searchable.push([title, g, figs, section]);
  });
  const runSearch = () => {
    const raw = dq.value.trim(); DECK_SEARCH[deck.sheet] = dq.value;
    const terms = raw ? parseQuery(raw) : [];
    let hits = 0;
    searchable.forEach(([title, g, figs, section]) => {
      let n = 0;
      figs.forEach(([f, c]) => { const ok = !terms.length || matches(c, terms); f.style.display = ok ? '' : 'none'; if (ok) n += c.q; });
      title.style.display = g.style.display = n ? '' : 'none';
      title.textContent = `${section} (${n})`;
      hits += n;
    });
    dqNote.textContent = raw ? (hits ? `${hits} card${hits === 1 ? '' : 's'} in this deck match \u201c${raw}\u201d` : `Nothing in this deck matches \u201c${raw}\u201d`) : '';
  };
  let dqT; dq.oninput = () => { clearTimeout(dqT); dqT = setTimeout(runSearch, 120); };
  if (dq.value) runSearch();

  if (deck.side.length) {
    const title = document.createElement('h3');
    title.className = 'section-title';
    title.textContent = `Sideboard (${deck.side.reduce((s,c)=>s+c.q,0)})`;
    body.appendChild(title);
    const g = document.createElement('div');
    g.className = 'grid small';
    deck.side.forEach(c => g.appendChild(cardFigure(c, { onClick: () => openDetail(c), binderSpotMark: true })));
    body.appendChild(g);
    const swaps = deck.side.filter(c => /^Swap for /.test(c.notes || ''));
    if (swaps.length) {
      const ul = document.createElement('div'); ul.className = 'pr-sub side-swaps';
      ul.innerHTML = '<b>Swaps:</b> ' + swaps.map(c => `${esc(c.n)} in \u2192 ${esc(c.notes.replace(/^Swap for /, ''))} out`).join(' &middot; ');
      body.appendChild(ul);
    }
  }
}
let CURRENT_DECK = null;
const DECK_SEARCH = {};

function pendingPanel(deck) {
  const ed = editsFor(deck);
  const box = document.createElement('div'); box.className = 'pend-panel';
  const outs = Object.entries(ed.out), ins = ed.add;
  box.innerHTML = `<h3>Pending changes</h3>
    ${outs.map(([n, q]) => `<div class="pend-line out">\u2212 ${q > 1 ? q + '\u00d7 ' : ''}${esc(n)}</div>`).join('')}
    ${ins.map(a => `<div class="pend-line in">+ ${esc(a.n)} <span class="pr-sub">${esc(a.s)} #${esc(a.cn)}${a.where ? ' \u00b7 from ' + esc(a.where) : ''}</span></div>`).join('')}
    ${ed.comp ? `<div class="pend-line in">Companion: ${esc(ed.comp.n)} <span class="pr-sub">(outside the 100)</span></div>` : ''}`;
  const acts = document.createElement('div'); acts.className = 'deck-actions';
  const save = document.createElement('button'); save.type = 'button'; save.className = 'btn primary'; save.textContent = 'Save changes';
  const undo = document.createElement('button'); undo.type = 'button'; undo.className = 'btn'; undo.textContent = 'Undo all';
  save.onclick = () => saveDeckEdits(deck);
  undo.onclick = () => { if (confirm('Throw away these changes?')) { DECK_EDITS[deck.sheet] = { out: {}, add: [] }; renderDeck(deck); } };
  acts.append(save, undo);
  box.append(acts);
  const note = document.createElement('p'); note.className = 'pr-sub';
  note.textContent = 'Save opens GitHub with the changes filled in. Tap Create (signed in as you) and the deck tab is updated within a couple of minutes.';
  box.append(note);
  return box;
}

function saveDeckEdits(deck) {
  const ed = editsFor(deck);
  const lines = [];
  Object.entries(ed.out).forEach(([n, q]) => lines.push(`- out: ${q > 1 ? q + ' ' : ''}${n}`));
  ed.add.forEach(a => lines.push(`- in: ${a.n} [${a.s} ${a.cn}]`));
  if (ed.comp) lines.push(`- companion: ${ed.comp.n} [${ed.comp.s} ${ed.comp.cn}]`);
  if (!lines.length) return;
  const phys = deckKind(deck);
  const moves = [];
  if (phys) {
    Object.keys(ed.out).forEach(n => moves.push(`* Take ${n} out of the deck and put it back where it belongs.`));
    ed.add.forEach(a => moves.push(`* Get ${a.n} (${a.s} #${a.cn})${a.where ? ' from ' + a.where : ''} and put it in the deck.`));
  }
  const body = `Changes to ${deck.sheet}:\n\n${lines.join('\n')}\n`
    + (moves.length ? `\nPhysical moves (for you, not read by the update):\n${moves.join('\n')}\n` : '');
  const url = `https://github.com/${REPO}/issues/new?title=${encodeURIComponent('Deck edit: ' + deck.sheet)}&body=${encodeURIComponent(body)}`;
  window.open(url, '_blank');
}

/* card picker for Replace / Add: cards you own that the deck can use, then which of your printings */
function openCardPicker(deck, replacing, restore) {
  const dlgP = el('prints'), grid = el('ppGrid');
  el('ppBack').style.display = 'none';
  el('ppTitle').textContent = replacing ? `Replace ${replacing.n}` : `Add a card to ${deck.sheet}`;
  const ci = deckCommanderCI(deck);
  const ed0 = editsFor(deck);
  const inDeck = new Set(deck.main.filter(c => !ed0.out[c.n]).map(c => frontLc(c.n)).concat(ed0.add.map(a => frontLc(a.n))));
  el('ppNote').innerHTML = `Cards you own${ci !== null ? ` in the commander\u2019s colours (${esc(ci || 'colorless')})` : ''}. Search, then tap one.`;
  const done = el('ppDone'); done.style.display = 'none';
  let q = el('ppSearch');
  if (!q) { q = document.createElement('input'); q.type = 'search'; q.id = 'ppSearch'; q.placeholder = 'Search your cards, e.g. o:equip t:cat'; q.autocomplete = 'off'; el('ppNote').after(q); }
  q.style.display = ''; q.value = '';
  const pool = BCARDS.filter(c => ci === null ? true : (c.cmd && [...String(c.ci || '')].every(x => ci.includes(x))));
  // filters: colour, type, mana value, rarity, sort
  let fb = el('ppFilters');
  if (!fb) {
    fb = document.createElement('div'); fb.id = 'ppFilters'; fb.className = 'pp-filters';
    fb.innerHTML = `<select id="ppColor"><option value="">Any colour</option></select>
      <select id="ppType"><option value="">Any type</option></select>
      <select id="ppMv"><option value="">Any mana value</option>${['0','1','2','3','4','5','6','7+'].map(v => `<option value="${v}">Mana value ${v}</option>`).join('')}</select>
      <select id="ppRarity"><option value="">Any rarity</option></select>
      <select id="ppSort"><option value="name">Sort: name</option><option value="mv">Sort: mana value</option><option value="price">Sort: price, high to low</option><option value="qty">Sort: most copies</option></select>
      <button class="reset" type="button" id="ppReset">Clear</button>`;
    q.after(fb);
    TYPE_WORDS.forEach(w => { const o = document.createElement('option'); o.value = w; o.textContent = w; el('ppType').append(o); });
  }
  fb.style.display = '';
  // colour and rarity choices come from what's in the pool
  const colSel = el('ppColor'), rarSel = el('ppRarity');
  colSel.length = 1; rarSel.length = 1;
  PIPS.map(p => p[0]).filter(n => pool.some(c => c.c === n)).forEach(n => { const o = document.createElement('option'); o.value = n; o.textContent = n; colSel.append(o); });
  [...new Set(pool.map(c => c.r))].filter(Boolean).sort(byRarity).forEach(r => { const o = document.createElement('option'); o.value = r; o.textContent = r; rarSel.append(o); });
  ['ppColor', 'ppType', 'ppMv', 'ppRarity'].forEach(id => el(id).value = '');
  el('ppSort').value = 'name';
  if (restore) { q.value = restore.q || ''; ['ppColor', 'ppType', 'ppMv', 'ppRarity', 'ppSort'].forEach(id => { if (restore[id] != null) el(id).value = restore[id]; }); }
  const mvOk = c => { const v = el('ppMv').value; if (!v) return true; if (/\bLand\b/.test(frontType(c))) return false; const m = manaValue(c); return v === '7+' ? m >= 7 : m === +v; };
  const draw = () => {
    const terms = parseQuery(q.value);
    const col = el('ppColor').value, typ = el('ppType').value, rar = el('ppRarity').value, sort = el('ppSort').value;
    let list = pool.filter(c => (!terms.length || matches(c, terms)) && (!col || c.c === col)
      && (!typ || (c.t || '').includes(typ)) && (!rar || c.r === rar) && mvOk(c));
    const cmp = { name: (a, b) => a.n.localeCompare(b.n), mv: (a, b) => isLand(a) - isLand(b) || manaValue(a) - manaValue(b) || a.n.localeCompare(b.n),
                  price: (a, b) => (b.p || 0) - (a.p || 0), qty: (a, b) => b.q - a.q || a.n.localeCompare(b.n) }[sort];
    list.sort(cmp);
    el('ppNote').innerHTML = `Cards you own${ci !== null ? ` in the commander\u2019s colours (${esc(ci || 'colorless')})` : ''} &middot; <b>${list.length}</b> match${list.length === 1 ? '' : 'es'}${list.length > 90 ? ', showing the first 90' : ''}. Tap one.`;
    list = list.slice(0, 90);
    grid.innerHTML = '';
    if (!list.length) { grid.innerHTML = '<div class="empty-deck">No matching cards.</div>'; return; }
    list.forEach(c => {
      const already = inDeck.has(frontLc(c.n));
      const f = cardFigure(c, { qtyBadge: false, small: true, onClick: already ? null : () => pickPrinting(deck, replacing, c) });
      const cap = document.createElement('div'); cap.className = 'reason'; cap.textContent = c.n; f.append(cap);
      if (already) {
        f.classList.add('pick-used'); f.title = `${c.n} is already in this deck`;
        const b = document.createElement('span'); b.className = 'pend-tag used'; b.textContent = 'IN DECK'; f.querySelector('.fwrap').append(b);
      }
      grid.append(f);
    });
  };
  let t; q.oninput = () => { clearTimeout(t); t = setTimeout(draw, 140); };
  ['ppColor', 'ppType', 'ppMv', 'ppRarity', 'ppSort'].forEach(id => el(id).onchange = draw);
  el('ppReset').onclick = () => { q.value = ''; ['ppColor', 'ppType', 'ppMv', 'ppRarity'].forEach(id => el(id).value = ''); el('ppSort').value = 'name'; draw(); };
  draw();
  if (!dlgP.open) dlgP.showModal();
  if (restore) setTimeout(() => { dlgP.scrollTop = restore.scroll || 0; }, 0);
  else setTimeout(() => q.focus(), 50);
}
// [[SET, NUM], ...] for a Collection row: its exact printings (merged rows list several)
function rowPrints(x) {
  if (x.pr) return x.pr;
  const ss = String(x.s || '').split(',').map(v => v.trim().toUpperCase()), ns = String(x.cn || '').split(',').map(v => v.trim()).filter(Boolean);
  return ns.map((n, k) => [ss[k] || ss[0], n]);
}
function ownedPrintings(name) {
  const out = [], seen = new Set();
  CARDS.filter(x => x.n === name).forEach(x => {
    rowPrints(x).forEach(([set, n], k) => {
      const key = set + ' ' + n;
      if (seen.has(key)) return;
      seen.add(key);
      out.push({ s: set, cn: n, c: x, img: k === 0 ? (x.th || x.i) : '' });
    });
  });
  return out;
}
// physically built decks (Jodah, Najeela) that hold this exact printing
function builtDecksWith(name, set, cn) {
  const front = x => String(x || '').split(' // ')[0].trim().toLowerCase();
  const nm = front(name), out = [];
  DECKS.forEach(d => {
    if (deckKind(d) !== 'built deck') return;
    const q = [...(d.main || []), ...(d.side || [])]
      .filter(x => {
        if (front(x.n) !== nm) return false;
        // merged rows list several printings ("CMM, FDN" / "32, 497"); match any of them
        const ss = String(x.s || '').split(',').map(v => v.trim().toUpperCase()), ns = String(x.cn || '').split(',').map(v => v.trim());
        const want = String(set).split(',').map(v => v.trim().toUpperCase());
        return ns.some((n, k) => n === String(cn).trim() && want.includes(ss[k] || ss[0]));
      })
      .reduce((t, x) => t + (x.q || 1), 0);
    if (q) out.push({ label: String(d.sheet || d.name).replace(/\s+Commander$/i, ''), q });
  });
  return out;
}
// where to get a free copy of this exact printing: a precon that still holds one, the binder, or the boxes
function copySource(name, set, cn, exceptSheet) {
  const nm = frontLc(name), S = String(set).toUpperCase(), N = String(cn).trim();
  const same = x => frontLc(x.n) === nm && String(x.s || '').split(',')[0].trim().toUpperCase() === S && String(x.cn || '').split(',')[0].trim() === N;
  const built = DECKS.filter(d => deckKind(d) === 'built deck' && d.sheet !== exceptSheet).flatMap(d => [...(d.main || []), ...(d.side || [])].filter(same));
  const taken = {};
  built.forEach(x => { const o = String(x.pulled || '').split(' \u00b7 ')[0].trim(); taken[o] = (taken[o] || 0) + (x.q || 1); });
  const own = CARDS.filter(x => frontLc(x.n) === nm && rowPrints(x).some(([a, b]) => a === S && b === N)).reduce((t, x) => t + x.q, 0);
  const precons = DECKS.filter(d => deckKind(d) === 'precon').map(d => ({ d, n: [...(d.main || []), ...(d.side || [])].filter(same).reduce((t, x) => t + (x.q || 1), 0) })).filter(p => p.n);
  const inPrecons = precons.reduce((t, p) => t + p.n, 0);
  // a loose copy (binder or boxes) first, then a precon that still has one
  if (own - inPrecons - built.filter(x => !precons.some(p => p.d.sheet === String(x.pulled || '').split(' \u00b7 ')[0].trim())).reduce((t, x) => t + (x.q || 1), 0) > 0) {
    const spot = binderSpot(name);
    return spot ? `Chocobo Binder p.${spot.pg} #${spot.pk}` : 'the boxes';
  }
  const p = precons.find(p => p.n - (taken[p.d.sheet] || 0) > 0);
  return p ? p.d.sheet + ' precon' : 'another deck (it would be shared)';
}
// for one card name: what each precon still holds, and which built decks took its copies
function preconState(name) {
  const nm = frontLc(name);
  const prKey = x => String(x.s || '').split(',')[0].trim().toUpperCase() + ' ' + String(x.cn || '').split(',')[0].trim();
  const base = x => String(x.pulled || '').split(' \u00b7 ')[0].trim();
  const owned = CARDS.filter(x => frontLc(x.n) === nm).reduce((t, x) => t + x.q, 0);
  const built = [], pre = {};
  DECKS.forEach(d => {
    const kind = deckKind(d);
    if (!kind) return;
    const es = [...(d.main || []), ...(d.side || [])].filter(x => frontLc(x.n) === nm);
    if (!es.length) return;
    if (kind === 'precon') pre[d.sheet] = { n: es.reduce((t, x) => t + (x.q || 1), 0), keys: new Set(es.map(prKey)), takers: [] };
    else es.forEach(x => built.push({ label: String(d.sheet).replace(/\s+Commander$/i, ''), x }));
  });
  // copies a built deck says it took from a precon
  const perPrint = {}, claimed = new Set();
  built.forEach(b => {
    const k = prKey(b.x), o = base(b.x);
    if (pre[o]) { if (!pre[o].takers.includes(b.label)) pre[o].takers.push(b.label); claimed.add(k + '|' + o); }
    perPrint[k] = (perPrint[k] || 0) + (b.x.q || 1);
  });
  Object.entries(pre).forEach(([sheet, p]) => { p.left = Math.max(0, p.n - p.takers.length); });
  // older built decks that don't say: if the copies don't add up, they came from a precon with that printing
  const builtCopies = Object.values(perPrint).reduce((t, q) => t + q, 0);
  let over = Object.values(pre).reduce((t, p) => t + p.left, 0) + builtCopies - owned;
  Object.entries(pre).forEach(([sheet, p]) => {
    if (over <= 0 || !p.left) return;
    const who = built.filter(b => !pre[base(b.x)] && p.keys.has(prKey(b.x))).map(b => b.label);
    if (!who.length) return;
    const t = Math.min(over, p.left);
    p.left -= t; over -= t;
    who.forEach(l => { if (!p.takers.includes(l)) p.takers.push(l); });
  });
  return pre;
}
function pickPrinting(deck, replacing, c, opts) {
  const swap = !!(opts && opts.swap);     // just changing which printing of a card in the deck
  const prints = ownedPrintings(c.n);
  const isCur = p => swap && String(p.s).toUpperCase() === String(c.s || '').split(',')[0].trim().toUpperCase() && String(p.cn).trim() === String(c.cn || '').split(',')[0].trim();
  const finish = p => {
    const ed = editsFor(deck);
    // picking again for the same card replaces your earlier pick instead of adding a second card
    if (replacing) ed.add = ed.add.filter(a => a.for !== replacing.n);
    if (isCur(p)) {           // back to the printing it already had: nothing to change
      delete ed.out[c.n];
      el('ppBack').style.display = 'none'; el('prints').close(); renderDeck(deck); return;
    }
    if (replacing) ed.out[replacing.n] = replacing.q;
    ed.add.push({ n: c.n, s: p.s, cn: p.cn, c, img: p.img || '', where: copySource(c.n, p.s, p.cn, deck.sheet), for: replacing ? replacing.n : null });
    el('ppBack').style.display = 'none';
    el('prints').close();
    renderDeck(deck);
  };
  if (prints.length <= 1) { finish(prints[0] || { s: c.s, cn: c.cn }); return; }
  const grid = el('ppGrid');
  const saved = { q: el('ppSearch') ? el('ppSearch').value : '', scroll: el('prints').scrollTop };
  if (el('ppDone')) el('ppDone').style.display = 'none';
  ['ppColor', 'ppType', 'ppMv', 'ppRarity', 'ppSort'].forEach(id => { if (el(id)) saved[id] = el(id).value; });
  const back = el('ppBack'); back.style.display = swap ? 'none' : '';
  back.onclick = () => openCardPicker(deck, replacing, saved);
  if (!el('prints').open) el('prints').showModal();
  el('prints').scrollTop = 0;
  el('ppTitle').textContent = `Which ${c.n}?`;
  el('ppNote').textContent = swap ? `You own ${prints.length} printings. Tap the one you want in this deck instead.` : `You own ${prints.length} printings. Tap the one going in the deck.`;
  if (el('ppSearch')) el('ppSearch').style.display = 'none';
  if (el('ppFilters')) el('ppFilters').style.display = 'none';
  grid.innerHTML = '';
  prints.forEach(p => {
    const src = p.img || `https://api.scryfall.com/cards/${encodeURIComponent(p.s.toLowerCase())}/${encodeURIComponent(p.cn)}?format=image&version=small`;
    const f = cardFigure(Object.assign({}, c, { i: src, th: src, s: p.s, cn: p.cn }), { qtyBadge: false, small: true, onClick: () => finish(p) });
    const cap = document.createElement('div'); cap.className = 'reason'; cap.textContent = `${p.s} #${p.cn}`; f.append(cap);
    if (isCur(p)) {
      const t = document.createElement('span'); t.className = 'pend-tag in'; t.textContent = 'IN THIS DECK';
      f.querySelector('.fwrap').append(t);
    }
    const used = builtDecksWith(c.n, p.s, p.cn);
    if (used.length) {
      const b = document.createElement('span'); b.className = 'pend-tag built'; b.textContent = used.map(u => u.label.toUpperCase()).join(' \u00b7 ');
      if (isCur(p)) b.style.top = '1.7rem';
      b.title = 'This printing is in your built ' + used.map(u => u.label).join(' and ') + ' deck';
      f.querySelector('.fwrap').append(b);
      const sub = document.createElement('div'); sub.className = 'reason built-note';
      // own copies vs one shared copy, and how many of this printing are still free
      const own = CARDS.filter(x => frontLc(x.n) === frontLc(c.n) && rowPrints(x).some(([a, b]) => a === String(p.s).toUpperCase() && b === String(p.cn)))
                       .reduce((t, x) => t + x.q, 0);
      const inUse = used.reduce((t, u) => t + u.q, 0);
      const names = used.map(u => u.label + (u.q > 1 ? ` (${u.q})` : '')).join(' & ');
      sub.textContent = inUse > own
        ? `Shared by ${names} (you have ${own})`
        : `In ${names}${used.length > 1 ? ' \u2014 each has its own' : ''}${own > inUse ? ` \u00b7 ${own - inUse} more of this printing` : ''}`;
      f.append(sub);
    }
    grid.append(f);
  });
}

/* ============================== deck builder ============================== */
let builderBuilt = false;
let bview = [];
let bdrawn = 0;
const bstate = { q:'', colors:new Set(), btype:'', brarity:'' };
let currentDeck = {};      // name -> qty (the commander is kept separately)
let deckFmt = '';          // '', 'cmd', 'std', 'mod'
let commander = '';        // card name
let pickingCmdr = false;   // grid shows commander candidates instead of deck cards
let deckTab = false;       // left side shows the deck as columns by mana value
let savedDecks = {};       // title -> {fmt, cmdr, cards:{name:qty}}

const BASICS = ['Plains','Island','Swamp','Mountain','Forest','Wastes'];
const BASIC_CI = { Plains:'W', Island:'U', Swamp:'B', Mountain:'R', Forest:'G', Wastes:'' };
const FMT_NAME = { cmd:'Commander', std:'Standard', mod:'Modern' };
// one entry per card name, copies summed over every printing you own
const BCARDS = (() => {
  const m = new Map();
  CARDS.forEach(c => {
    const e = m.get(c.n);
    if (e) { e.q += c.q; if (!e.i && c.i) { e.i = c.i; e.th = c.th; } }
    else m.set(c.n, { ...c });
  });
  return [...m.values()].sort((a, b) => a.n.localeCompare(b.n));
})();
const BYNAME = new Map(BCARDS.map(c => [c.n, c]));
const frontType = c => String(c.t || '').split('//')[0];
const isBasic = n => BASICS.includes(n) || /^Snow-Covered /.test(n);
const canLead = c => (/\bLegendary\b/.test(frontType(c)) && /\bCreature\b/.test(frontType(c))) || /can be your commander/i.test(c.o || '');
const anyNumber = c => /a deck can have any number of cards named/i.test(c.o || '');

function deckColors() {
  if (deckFmt === 'cmd') return commander ? ((BYNAME.get(commander) || {}).ci || '') : null;
  const s = new Set();
  Object.keys(currentDeck).forEach(n => { const c = BYNAME.get(n); if (c) [...String(c.ci || '')].forEach(x => s.add(x)); });
  return s.size ? [...s].join('') : null;
}
function ciOk(c) {
  if (deckFmt !== 'cmd' || !commander) return true;
  const allowed = (BYNAME.get(commander) || {}).ci || '';
  return [...String(c.ci || '')].every(x => allowed.includes(x));
}
function legal(c) {
  if (deckFmt === 'std') return !!c.std;
  if (deckFmt === 'mod') return !!c.mod;
  if (deckFmt === 'cmd') return !!c.cmd && ciOk(c);
  return true;
}
function basicOk(n) {
  if (deckFmt !== 'cmd' || !commander) return true;
  const allowed = (BYNAME.get(commander) || {}).ci || '';
  return n === 'Wastes' || /^Snow-Covered Wastes/.test(n) ? true : [...(BASIC_CI[n.replace(/^Snow-Covered /, '')] || '')].every(x => allowed.includes(x));
}
function allowedInDeck(n) {
  if (isBasic(n)) return basicOk(n);
  const c = BYNAME.get(n);
  return !!c && legal(c) && n !== commander;
}
function removeNotAllowed() {
  const bad = Object.keys(currentDeck).filter(n => !allowedInDeck(n));
  if (!bad.length) return;
  if (!confirm(`Remove ${bad.length} card${bad.length === 1 ? '' : 's'} that aren't allowed?\n\n${bad.join('\n')}`)) return;
  bad.forEach(n => delete currentDeck[n]);
  refreshBuilder();
}
function capFor(c) {
  const owned = c.q || 1;
  if (anyNumber(c)) return owned;
  if (deckFmt === 'cmd') return 1;
  if (deckFmt === 'std' || deckFmt === 'mod') return Math.min(owned, 4);
  return owned;
}

/* ---- what a card does in a deck (rough, from its rules text) ---- */
function roles(c) {
  if (!c) return [];
  const t = frontType(c), o = (c.o || '').toLowerCase(), r = [];
  if (/\bLand\b/.test(t)) return ['land'];
  const mv = manaValue(c);
  if ((/\{t\}: add /.test(o) && mv <= 4) ||
      /search your library for (up to (one|two|three) )?(a |an |two )?(basic )?(land|forest|plains|island|swamp|mountain)/.test(o) ||
      /put (a|up to \w+) land cards? [^.]*onto the battlefield/.test(o)) r.push('ramp');
  if (/draws? (a|two|three|four|x|that many|\w+) cards?|draw cards equal/.test(o)) r.push('draw');
  if (/(destroy|exile) all |each creature gets -|deals \w+ damage to each creature|return all (nonland|creatures)|destroy each /.test(o)) r.push('wipe');
  else if (/(destroy|exile) (target|up to one target|another target) |counter target |return target (creature|nonland permanent|permanent)[^.]*to its owner's hand|deals \w+ damage to (target creature|any target|target permanent)|target creature gets -\d|fights? (target|another target|up to one target)/.test(o)) r.push('removal');
  if (/(hexproof|indestructible|protection from|phases? out|shroud)/.test(o) && /(Instant|Equipment|Sorcery)/.test(t)) r.push('protect');
  return r;
}
const ROLE_NAME = { land:'Lands', ramp:'Ramp', draw:'Card draw', removal:'Removal', wipe:'Board wipes', protect:'Protection' };
const CMD_TARGET = { land:37, ramp:10, draw:10, removal:8, wipe:2, protect:2 };

/* ---- no-brainer staples: picked only from cards you own ---- */
const STAPLES = {
  ramp: ['Sol Ring','Arcane Signet',"Commander's Sphere",'Fellwar Stone','Mind Stone','Chromatic Lantern','Thought Vessel',
         "Wayfarer's Bauble",'Everflowing Chalice','Coalition Relic','Gilded Lotus','Timeless Lotus','Birds of Paradise',
         'Llanowar Elves','Elvish Mystic','Fyndhorn Elves','Delighted Halfling','Lotus Cobra','Cultivate',"Kodama's Reach",
         'Farseek',"Nature's Lore",'Three Visits','Rampant Growth','Skyshroud Claim','Explosive Vegetation',
         'Sakura-Tribe Elder','Wood Elves','Utopia Sprawl','Smothering Tithe','Bloom Tender','Paradise Druid'],
  draw: ['Rhystic Study','Mystic Remora','Phyrexian Arena','Sylvan Library',"Night's Whisper",'Sign in Blood','Harmonize',
         'Beast Whisperer','Guardian Project','Skullclamp','The Great Henge','Esper Sentinel','Brainstorm','Ponder',
         'Preordain','Fact or Fiction','Read the Bones','Toski, Bearer of Secrets',"Garruk's Uprising",'Mulldrifter',
         'Kindred Discovery','Return of the Wildspeaker','Deep Analysis','Pull from Tomorrow','Shamanic Revelation',
         'Tamiyo\'s Safekeeping','Welcome to . . . // Jurassic Park'],
  removal: ['Swords to Plowshares','Path to Exile','Beast Within','Generous Gift','Chaos Warp','Anguished Unmaking',
            "Assassin's Trophy",'Infernal Grasp','Go for the Throat','Feed the Swarm','Rapid Hybridization','Pongify',
            'Counterspell','Arcane Denial','Swan Song','Negate',"Dovin's Veto",'Mana Drain','Lightning Bolt','Abrade',
            "Nature's Claim",'Despark','Vindicate','Mortify','Putrefy','Void Rend','Stroke of Midnight','Reality Shift',
            'Fateful Absence','Bitter Triumph','Heartless Act','Doom Blade','Murder','Mortality Spear','Casualties of War',
            'Assassinate','Rip Apart','Prismari Command','Quandrix Command','Witherbloom Command','Decisive Denial'],
  wipe: ['Toxic Deluge','Blasphemous Act','Wrath of God','Damnation','Austere Command','Cyclonic Rift','Farewell',
         'Sunfall','Supreme Verdict','Vanquish the Horde','Culling Ritual','Evacuation','Hour of Devastation',
         'Tragic Arrogance','Day of Judgment','Kindred Dominance'],
  protect: ['Heroic Intervention','Lightning Greaves','Swiftfoot Boots',"Teferi's Protection",'Flawless Maneuver',
            'Boros Charm',"Tyvar's Stand",'Snakeskin Veil','Deflecting Swat',"Akroma's Will",'Clever Concealment',
            'Wrap in Vigor','Golden Argosy'],
  land: ['Command Tower','Exotic Orchard','Path of Ancestry','Reflecting Pool','Fabled Passage','Evolving Wilds',
         'Terramorphic Expanse','City of Brass','Mana Confluence','Command Beacon','Reliquary Tower',"Rogue's Passage",
         'Myriad Landscape','Ancient Ziggurat','Secluded Courtyard','Unclaimed Territory','Cavern of Souls',
         'Plaza of Heroes','Multiversal Passage','Spire of Industry','Arcane Sanctum','Opulent Palace','Crumbling Necropolis',
         'Savage Lands','Seaside Citadel','Jungle Shrine','Nomad Outpost','Mystic Monastery','Sandsteppe Citadel','Frontier Bivouac'],
};
const STAPLE_RE = { ramp: /^(Talisman of |.+ Signet$|.+ Locket$)/, land: /^Thriving / };
function ownedStaples(cat) {
  const out = [], seen = new Set();
  const take = c => { if (c && !seen.has(c.n) && legal(c) && c.n !== commander) { seen.add(c.n); out.push(c); } };
  STAPLES[cat].forEach(n => take(BYNAME.get(n)));
  if (STAPLE_RE[cat]) BCARDS.forEach(c => { if (STAPLE_RE[cat].test(c.n)) take(c); });
  if (cat === 'land') {
    // on-colour dual / tri lands you own
    const cols = deckColors();
    if (cols && cols.length >= 2) BCARDS.forEach(c => {
      if (/\bLand\b/.test(frontType(c)) && !isBasic(c.n) && String(c.ci || '').length >= 2
          && [...c.ci].every(x => cols.includes(x))) take(c);
    });
  }
  // only colours the deck can play: the commander's colour identity in Commander,
  // otherwise the colours of the cards already in the deck (colourless only until you add some)
  if (deckFmt === 'cmd' && !commander) return [];
  const cols = deckColors() || '';
  return out.filter(c => [...String(c.ci || '')].every(x => cols.includes(x)));
}

/* ---- synergy: themes and creature types the chosen cards share ---- */
const THEMES = [
  ['tokens', /create[^.]*token/], ['+1/+1 counters', /\+1\/\+1 counter/], ['lifegain', /gains? [^.]*life|lifelink/],
  ['sacrifice', /sacrifices? (a|another|an)\b/], ['graveyard', /from (your|a) graveyard|\bmill/],
  ['landfall', /landfall|whenever a land (you control )?enters/], ['artifacts', /\bartifacts?\b/],
  ['enchantments', /\benchantments?\b/], ['equipment', /\bequip/], ['spells', /instant or sorcery/],
  ['flying', /\bflying\b/], ['legends', /\blegendary\b/], ['blink', /exile [^.]*return [^.]*to the battlefield/],
  ['proliferate', /proliferate/], ['draw triggers', /whenever you draw/], ['attacking', /whenever [^.]* attacks/],
  ['mana', /add (one mana of any color|\{[wubrgc]\}\{)/], ['planeswalkers', /planeswalker|loyalty/],
];
function subtypes(c) {
  const t = frontType(c); const i = t.indexOf('—');
  return i < 0 ? [] : t.slice(i + 1).trim().split(/\s+/).filter(Boolean);
}
function suggestions() {
  const chosen = Object.keys(currentDeck).map(n => BYNAME.get(n)).filter(Boolean);
  const lead = commander ? BYNAME.get(commander) : null;
  const pool = lead ? [lead, lead, lead, ...chosen] : chosen;   // the commander counts triple
  if (!pool.length) return { themes: [], cards: [] };
  const themeW = {}, typeW = {};
  pool.forEach(c => {
    const o = (c.o || '').toLowerCase();   // themes come from rules text, not the type line
    THEMES.forEach(([k, re]) => { if (re.test(o)) themeW[k] = (themeW[k] || 0) + 1; });
    if (/\bCreature\b/.test(frontType(c))) subtypes(c).forEach(s => typeW[s] = (typeW[s] || 0) + 1);
  });
  const leadText = lead ? (lead.o || '') : '';
  Object.keys(typeW).forEach(s => { if (leadText.includes(s)) typeW[s] += 4; });   // commander cares about this type
  const themes = Object.entries(themeW).filter(([, w]) => w >= 2).sort((a, b) => b[1] - a[1]).slice(0, 6);
  const tribes = Object.entries(typeW).filter(([, w]) => w >= 3).sort((a, b) => b[1] - a[1]).slice(0, 3);
  const scored = [];
  BCARDS.forEach(c => {
    if (currentDeck[c.n] || c.n === commander || !legal(c) || /\bLand\b/.test(frontType(c))) return;
    const o = (c.o || '').toLowerCase() + ' ' + frontType(c).toLowerCase();
    let score = 0; const why = [];
    themes.forEach(([k, w]) => { const re = THEMES.find(x => x[0] === k)[1]; if (re.test(o)) { score += w; why.push(k); } });
    const st = subtypes(c);
    tribes.forEach(([s, w]) => { if (st.includes(s) || (c.o || '').includes(s)) { score += w * 1.5; why.push(s); } });
    if (score > 0) scored.push({ c, score, why });
  });
  scored.sort((a, b) => b.score - a.score || a.c.n.localeCompare(b.c.n));
  return { themes: themes.map(x => x[0]).concat(tribes.map(x => x[0])), cards: scored.slice(0, 30) };
}

function mixCounts() {
  const m = { land:0, ramp:0, draw:0, removal:0, wipe:0, protect:0 };
  Object.entries(currentDeck).forEach(([n, q]) => {
    if (isBasic(n)) { m.land += q; return; }
    roles(BYNAME.get(n)).forEach(r => m[r] += q);
  });
  return m;
}

function loadStore() {
  try {
    const raw = localStorage.getItem(STORE_KEY);
    savedDecks = raw ? JSON.parse(raw) : {};
  } catch (e) { savedDecks = {}; }
}
function saveStore() {
  try { localStorage.setItem(STORE_KEY, JSON.stringify(savedDecks)); }
  catch (e) { alert("Couldn't save to this browser's storage. Your deck is still here until you reload the page."); }
}

function initBuilder() {
  builderBuilt = true;
  loadStore();

  const bpipWrap = el('bpips');
  PIPS.forEach(([name, letter]) => {
    const b = document.createElement('button');
    b.className = 'pip'; b.type = 'button';
    b.dataset.c = name; b.setAttribute('aria-pressed', 'false'); b.title = name;
    b.innerHTML = `<span>${letter}</span>`;
    b.onclick = () => {
      bstate.colors.has(name) ? bstate.colors.delete(name) : bstate.colors.add(name);
      b.setAttribute('aria-pressed', bstate.colors.has(name));
      if (deckTab) setDeckTab(false); else bapply();
    };
    bpipWrap.appendChild(b);
  });

  // commander: the grid switches to the cards you own that can lead a deck
  el('bfmt').onchange = e => {
    deckFmt = e.target.value;
    el('bcmdrBtn').hidden = deckFmt !== 'cmd';
    pickingCmdr = deckFmt === 'cmd' && !commander;
    refreshBuilder();
  };
  el('bcmdrBtn').onclick = () => { pickingCmdr = !pickingCmdr || !commander; refreshBuilder(); };

  let bt;
  // results show under "Add cards", so searching or filtering from the deck grid goes there
  const toResults = () => { if (deckTab) setDeckTab(false); else bapply(); };
  el('bq').oninput = e => { bstate.q = e.target.value; clearTimeout(bt); bt = setTimeout(() => bstate.q.trim() ? toResults() : bapply(), 140); };
  typeOptions(el('btype'));
  el('btype').onchange = e => { bstate.btype = e.target.value; toResults(); };
  fillSelect(el('brarity'), [...new Set(BCARDS.map(c => c.r))].filter(Boolean).sort(byRarity));
  el('brarity').onchange = e => { bstate.brarity = e.target.value; toResults(); };
  el('breset').onclick = () => {
    bstate.q = ''; bstate.colors.clear(); bstate.btype = ''; bstate.brarity = '';
    el('bq').value = ''; el('btype').value = ''; el('brarity').value = '';
    [...bpipWrap.children].forEach(b => b.setAttribute('aria-pressed', 'false'));
    bapply();
  };

  new IntersectionObserver(entries => {
    if (entries[0].isIntersecting && bdrawn < bview.length) bdraw();
  }, { rootMargin: '600px' }).observe(el('bsentinel'));

  el('suggestBtn').onclick = () => { el('bsuggest').hidden = false; renderSuggest(); el('bsuggest').scrollIntoView({ behavior: 'smooth', block: 'start' }); };
  el('starterBtn').onclick = starterBase;
  el('removeBad').onclick = removeNotAllowed;
  el('tabAdd').onclick = () => setDeckTab(false);
  el('tabDeck').onclick = () => setDeckTab(true);
  el('bbarDeck').onclick = () => { setDeckTab(true); window.scrollTo({ top: 0 }); };
  el('bbarSuggest').onclick = () => el('suggestBtn').click();
  el('blistWrap').ontoggle = () => renderDeckPanel();
  el('saveDeck').onclick = () => deckEdit ? sendDeckEdit() : saveCurrentDeck();
  el('exportDeck').onclick = exportCurrentDeck;
  el('shareDeck').onclick = shareCurrentDeck;
  el('excelDeck').onclick = exportForExcel;
  el('clearDeck').onclick = () => {
    if (deckEdit) { stopDeckEdit(); return; }
    if (confirm('Clear the current deck list?')) { currentDeck = {}; refreshBuilder(); }
  };

  refreshBuilder();
  renderSavedList();
}

function setDeckTab(on) {
  deckTab = on;
  document.body.classList.toggle('deck-tab', on);
  if (on) pickingCmdr = false;
  el('tabAdd').classList.toggle('active', !on);
  el('tabDeck').classList.toggle('active', on);
  ['bgrid', 'bsentinel'].forEach(id => el(id).style.display = on ? 'none' : '');
  if (on) { el('bsuggest').hidden = true; el('bpickNote').hidden = true; }
  el('bdeckgrid').hidden = !on;
  refreshBuilder();
}

/* ---- deck grid: piles by mana value, lands in their own pile ---- */
function renderDeckGrid() {
  const box = el('bdeckgrid');
  box.innerHTML = '';
  const piles = new Map([['Commander', []], ['0', []], ['1', []], ['2', []], ['3', []], ['4', []], ['5', []], ['6', []], ['7+', []], ['Lands', []]]);
  if (deckFmt === 'cmd' && commander) piles.get('Commander').push({ n: commander, q: 1, c: BYNAME.get(commander), lead: true });
  Object.entries(currentDeck).forEach(([n, q]) => {
    const c = BYNAME.get(n);
    let key;
    if (isBasic(n) || (c && /\bLand\b/.test(frontType(c)))) key = 'Lands';
    else { const mv = c ? manaValue(c) : 0; key = mv >= 7 ? '7+' : String(mv); }
    const art = isBasic(n) ? BASIC_ART[n.replace(/^Snow-Covered /, '')] : null;
    piles.get(key).push({ n, q, c: c || (art ? { n, i: art.i, th: art.th, s: art.s, cn: art.cn, t: 'Basic Land', r: 'Common', q } : null), foil: !!art });
  });
  const total = [...piles.values()].reduce((s, p) => s + p.reduce((t, x) => t + x.q, 0), 0);
  if (!total) { box.innerHTML = '<div class="empty-deck">Your deck is empty. Switch to “Add cards” and click cards to add them.</div>'; return; }
  const wrap = document.createElement('div'); wrap.className = 'stacks';
  piles.forEach((cards, key) => {
    if (!cards.length) return;
    cards.sort((a, b) => a.n.localeCompare(b.n));
    const col = document.createElement('div'); col.className = 'stack';
    const cnt = cards.reduce((t, x) => t + x.q, 0);
    col.innerHTML = `<div class="stack-h">${key === 'Commander' || key === 'Lands' ? key : 'Mana ' + key} <span>${cnt}</span></div>`;
    cards.forEach(x => {
      const d = document.createElement('div'); d.className = 'sc' + (x.lead ? ' lead' : '') + (x.foil ? ' foil' : '') + (x.lead || allowedInDeck(x.n) ? '' : ' bad');
      const src = x.c && (x.c.i || x.c.th);
      d.innerHTML = (src ? `<img alt="${esc(x.n)}" src="${esc(src)}" loading="lazy">` : `<div class="sc-fb">${esc(x.n)}</div>`)
        + (x.q > 1 ? `<span class="qty">${x.q}&times;</span>` : '');
      d.title = x.lead ? `${x.n} — your commander` : `${x.n} — click to take ${x.q > 1 ? 'one copy' : 'it'} out`;
      if (x.c) { d.onmouseenter = e => showHover(x.c, e); d.onmousemove = moveHover; }
      d.onmouseleave = hideHover;
      d.onclick = () => { hideHover(); if (x.lead) openDetail(x.c); else changeQty(x.n, -1); };
      col.append(d);
    });
    wrap.append(col);
  });
  box.append(wrap);
}

function setCommander(c) {
  commander = c.n;
  delete currentDeck[c.n];
  pickingCmdr = false;
  refreshBuilder();
}

function refreshBuilder() {
  if (pickingCmdr && deckTab) { deckTab = false; el('tabAdd').classList.add('active'); el('tabDeck').classList.remove('active');
    ['bgrid', 'bsentinel'].forEach(id => el(id).style.display = ''); el('bdeckgrid').hidden = true; }
  const btn = el('bcmdrBtn');
  btn.textContent = pickingCmdr && commander ? 'Back to deck cards' : (commander ? 'Change commander' : 'Choose commander');
  el('bpickNote').hidden = !pickingCmdr || deckTab;
  bapply();
  renderDeckPanel();
  if (!el('bsuggest').hidden) renderSuggest();
}

function bapply() {
  const terms = parseQuery(bstate.q);
  bview = BCARDS.filter(c => {
    if (pickingCmdr) { if (!(canLead(c) && c.cmd)) return false; }
    else {
      if (c.n === commander) return false;
      if (!legal(c)) return false;
    }
    if (bstate.colors.size && !bstate.colors.has(c.c)) return false;
    if (bstate.btype && !(c.t || '').includes(bstate.btype)) return false;
    if (bstate.brarity && c.r !== bstate.brarity) return false;
    if (terms.length && !matches(c, terms)) return false;
    return true;
  });
  el('bgrid').innerHTML = ''; bdrawn = 0;
  bdraw();
  if (!bview.length) {       // say why nothing shows: a filter left on, the commander picker, or the deck's rules
    const on = [...bstate.colors, bstate.btype, bstate.brarity].filter(Boolean);
    const all = terms.length ? CARDS.filter(c => matches(c, terms)) : [];
    const d = document.createElement('div'); d.className = 'empty-deck'; d.style.gridColumn = '1 / -1';
    d.textContent = pickingCmdr ? 'No commanders match. You\u2019re picking a commander right now, so other cards are hidden.'
      : on.length ? `Nothing matches with these filters on: ${on.join(', ')}.`
      : all.length ? 'You own matching cards, but this deck can\u2019t use them (wrong colours or not legal in this format).'
      : 'None of your cards match that search.';
    if (on.length) {
      const b = document.createElement('button'); b.type = 'button'; b.className = 'link-btn'; b.textContent = 'Turn the filters off';
      b.onclick = () => { const q = el('bq').value; el('breset').onclick(); el('bq').value = bstate.q = q; bapply(); };
      d.append(' ', b);
    }
    el('bgrid').append(d);
  }
}

// which built decks (Jodah, Najeela, Arahbo...) hold a card, and how many of your copies are still free
function builtUse(name) {
  const nm = frontLc(name);
  const prKey = x => String(x.s || '').split(',')[0].trim().toUpperCase() + ' ' + String(x.cn || '').split(',')[0].trim();
  const labels = [], perPrint = {};
  DECKS.forEach(d => {
    if (deckKind(d) !== 'built deck') return;
    const es = [...(d.main || []), ...(d.side || [])].filter(x => frontLc(x.n) === nm);
    if (!es.length) return;
    labels.push(String(d.sheet).replace(/\s+Commander$/i, ''));
    es.forEach(x => { const k = prKey(x); perPrint[k] = (perPrint[k] || 0) + (x.q || 1); });
  });
  if (!labels.length) return null;
  const rows = CARDS.filter(x => frontLc(x.n) === nm);
  const owned = rows.reduce((t, x) => t + x.q, 0);
  // a printing used by more decks than you have copies of it is one shared copy
  const used = Object.entries(perPrint).reduce((t, [k, q]) => {
    const [ps, pn] = k.split(' ');
    const own = rows.filter(x => rowPrints(x).some(([a, b]) => a === ps && b === pn)).reduce((s, x) => s + x.q, 0);
    return t + (own ? Math.min(q, own) : q);
  }, 0);
  return { labels, free: Math.max(0, owned - used), owned };
}
function bdraw() {
  const grid = el('bgrid');
  const slice = bview.slice(bdrawn, bdrawn + 60);
  const frag = document.createDocumentFragment();
  slice.forEach(c => {
    const fig = cardFigure(c, { qtyBadge: false, small: true, onClick: () => pickingCmdr ? setCommander(c) : toggleCard(c) });
    fig.dataset.deckName = c.n;
    addZoom(fig, c);
    fig.title = pickingCmdr ? `Make ${c.n} your commander` : `Click to add ${c.n}`;
    if (pickingCmdr) {
      const cap = document.createElement('div'); cap.className = 'reason';
      cap.textContent = `${c.n} \u00b7 ${c.ci || 'colorless'}`;
      fig.append(cap);
    }
    // already in a built deck: say which, and whether you have a free copy
    const bu = builtUse(c.n);
    if (bu) {
      const t = document.createElement('span'); t.className = 'pend-tag built';
      t.textContent = 'IN ' + bu.labels.join(' \u00b7 ').toUpperCase();
      fig.querySelector('.fwrap').append(t);
      const cap = document.createElement('div'); cap.className = 'reason built-note';
      cap.textContent = bu.free ? `${bu.free} free cop${bu.free === 1 ? 'y' : 'ies'}` : 'no free copy \u2014 would be shared';
      fig.append(cap);
      fig.title += ` \u2014 in ${bu.labels.join(' & ')}${bu.free ? `, ${bu.free} free` : ', no free copy'}`;
    }
    frag.appendChild(fig);
  });
  grid.appendChild(frag);
  bdrawn += slice.length;
  markInDeck();
}

/* rainbow border (and a count) on cards that are already in the deck */
function markInDeck() {
  document.querySelectorAll('#bgrid figure[data-deck-name], #bsuggest figure[data-deck-name]').forEach(fig => {
    const n = fig.dataset.deckName, q = pickingCmdr ? 0 : (currentDeck[n] || 0);
    fig.classList.toggle('in-deck', q > 0);
    if (!pickingCmdr) {
      const c = BYNAME.get(n), full = c && q > 0 && q >= capFor(c);
      fig.title = full ? `Click to take ${n} out of the deck` : (q > 0 ? `Click to add another ${n}` : `Click to add ${n}`);
    }
    let b = fig.querySelector('.deck-n');
    if (q > 0) {
      if (!b) { b = document.createElement('span'); b.className = 'deck-n'; fig.querySelector('.fwrap').append(b); }
      b.textContent = q > 1 ? q + '\u00d7 in deck' : 'in deck';
    } else if (b) b.remove();
  });
}

/* clicking a card: adds it; once you have as many as the deck allows, the next click takes it out
   (Commander: click in, click out. Standard / Modern: each click adds a copy up to 4, then the next click removes them) */
function toggleCard(c) {
  if (!legal(c) || c.n === commander) return;
  const have = currentDeck[c.n] || 0;
  if (have > 0 && have >= capFor(c)) { hideHover(); delete currentDeck[c.n]; renderDeckPanel(); if (!el('bsuggest').hidden) renderSuggest(); }
  else addToDeck(c);
}

function addToDeck(c) {
  if (!legal(c) || c.n === commander) return;
  const have = currentDeck[c.n] || 0;
  if (have >= capFor(c)) return;
  currentDeck[c.n] = have + 1;
  renderDeckPanel();
  if (!el('bsuggest').hidden) renderSuggest();
}
function changeQty(name, delta) {
  hideHover();
  const next = (currentDeck[name] || 0) + delta;
  if (next <= 0) delete currentDeck[name];
  else currentDeck[name] = next;
  renderDeckPanel();
}

/* ---- card preview while hovering the deck list ---- */
function showHover(c, e) {
  if (!canHover) return;            // phones: a tap opens or removes the card instead
  const src = c && hiRes(c.i || c.th);
  const img = el('hoverCard');
  if (!src) { img.hidden = true; return; }
  // an open pop-up sits on top of the page, so the preview has to live inside it to show above it
  const host = document.querySelector('dialog[open]') || document.body;
  if (img.parentNode !== host) host.append(img);
  img.src = src; img.hidden = false; moveHover(e);
}
function moveHover(e) {
  const img = el('hoverCard');
  if (img.hidden) return;
  const w = 300, h = w * 680 / 488;
  let x = e.clientX + 28;                            // to the right of the pointer, or the left when there's no room
  if (x + w > window.innerWidth - 8) x = e.clientX - w - 28;
  if (x < 8) x = 8;
  let y = Math.min(Math.max(8, e.clientY - h / 2), window.innerHeight - h - 8);
  img.style.left = x + 'px'; img.style.top = y + 'px';
}
function hideHover() { el('hoverCard').hidden = true; }

function starterBase() {
  if (deckFmt === 'cmd' && !commander) { alert('Choose your commander first.'); return; }
  if (!deckFmt) { alert('Pick a format first (Commander, Standard or Modern).'); return; }
  const isCmd = deckFmt === 'cmd';
  const want = isCmd ? { ramp:10, draw:8, removal:8, wipe:2, protect:2 } : { removal:4, draw:2 };
  const m = mixCounts();
  const addOne = c => { const per = isCmd ? 1 : Math.min(capFor(c), 2); if (currentDeck[c.n]) return 0; currentDeck[c.n] = per; return per; };
  Object.keys(want).forEach(cat => {
    for (const c of ownedStaples(cat)) { if (m[cat] >= want[cat]) break; m[cat] += addOne(c); }
  });
  if (isCmd) {
    // fixing and utility lands, then basics in your commander's colours up to 37 lands
    const cols = (BYNAME.get(commander) || {}).ci || '';
    const nonbasicCap = cols.length >= 2 ? 22 : 8;
    let nb = Object.keys(currentDeck).filter(n => !isBasic(n) && roles(BYNAME.get(n)).includes('land')).length;
    for (const c of ownedStaples('land')) { if (nb >= nonbasicCap || m.land >= CMD_TARGET.land) break; if (!currentDeck[c.n]) { currentDeck[c.n] = 1; nb++; m.land++; } }
    const basics = cols ? [...cols].map(x => Object.keys(BASIC_CI).find(b => BASIC_CI[b] === x)) : ['Wastes'];
    let i = 0;
    while (m.land < CMD_TARGET.land) { const b = basics[i++ % basics.length]; currentDeck[b] = (currentDeck[b] || 0) + 1; m.land++; }
  }
  refreshBuilder();
}

function renderSuggest() {
  const box = el('bsuggest');
  box.innerHTML = '';
  const head = document.createElement('div'); head.className = 'sg-head';
  const s = suggestions();
  head.innerHTML = `<h3>Suggestions from your collection</h3>
    <button class="link-btn" type="button" id="sgClose">hide</button>`;
  box.append(head);
  el('sgClose').onclick = () => { box.hidden = true; };
  const section = (title, note, cards, why) => {
    if (!cards.length) return;
    const h = document.createElement('h4'); h.className = 'sg-title';
    h.innerHTML = `${esc(title)}${note ? ` <span>${esc(note)}</span>` : ''}`;
    box.append(h);
    const g = document.createElement('div'); g.className = 'grid small';
    cards.forEach((c, k) => {
      const fig = cardFigure(c, { qtyBadge: false, small: true, onClick: () => toggleCard(c) });
      fig.dataset.deckName = c.n;
      addZoom(fig, c);
      fig.title = `Click to add ${c.n}`;
      const cap = document.createElement('div'); cap.className = 'reason';
      cap.textContent = c.n + (why && why[k] ? ' · ' + why[k] : '');
      fig.append(cap);
      g.append(fig);
    });
    box.append(g);
    markInDeck();
  };
  if (!deckFmt) {
    const p = document.createElement('p'); p.className = 'sg-note';
    p.textContent = 'Pick a format first. Suggestions only show cards that are legal in it (and in your commander’s colours for Commander).';
    box.append(p);
  }
  if (s.cards.length) section('Fits your deck', 'shares: ' + s.themes.join(', '), s.cards.map(x => x.c), s.cards.map(x => x.why.slice(0, 2).join(', ')));
  else {
    const p = document.createElement('p'); p.className = 'sg-note';
    p.textContent = 'Add a few cards (or choose a commander) and the suggestions will follow what they have in common.';
    box.append(p);
  }
  const m = mixCounts();
  if (deckFmt === 'cmd' && !commander) {
    const p = document.createElement('p'); p.className = 'sg-note';
    p.textContent = 'Choose your commander to see the staples that fit its colours.';
    box.append(p);
  } else if (deckFmt !== 'cmd' && !deckColors()) {
    const p = document.createElement('p'); p.className = 'sg-note';
    p.textContent = 'Staples below are colourless only. Add a few cards and they\u2019ll widen to your deck\u2019s colours.';
    box.append(p);
  }
  ['ramp','draw','removal','wipe','protect','land'].forEach(cat => {
    const list = ownedStaples(cat).filter(c => !currentDeck[c.n]);
    const note = deckFmt === 'cmd' ? `${m[cat]} of about ${CMD_TARGET[cat]} in the deck` : `${m[cat]} in the deck`;
    section(`Staples: ${ROLE_NAME[cat]}`, note, list.slice(0, 18), null);
  });
}

function renderDeckPanel() {
  renderEditNote();
  const list = el('bdecklist');
  el('blistSum').textContent = `Card list (${Object.keys(currentDeck).filter(n => !isBasic(n)).length}) \u2014 ${el('blistWrap').open ? 'hide' : 'show'}`;
  const names = Object.keys(currentDeck).filter(n => !isBasic(n));
  const basicsN = Object.keys(currentDeck).filter(isBasic);
  const total = Object.values(currentDeck).reduce((s, q) => s + q, 0) + (commander && deckFmt === 'cmd' ? 1 : 0);
  el('tabDeckN').textContent = total ? `(${total})` : '';
  el('bbarN').textContent = `${total}${deckFmt === 'cmd' ? '/100' : ''} card${total === 1 ? '' : 's'}`;
  markInDeck();
  if (deckTab) renderDeckGrid();
  const goal = deckFmt === 'cmd' ? ' of 100' : (deckFmt ? ' (60 minimum)' : '');
  el('bcount').textContent = `${total} card${total === 1 ? '' : 's'}${goal}${deckFmt ? ' · ' + FMT_NAME[deckFmt] : ''}`;

  const cbox = el('bcmdrBox');
  if (deckFmt === 'cmd' && commander) {
    const c = BYNAME.get(commander) || {};
    cbox.hidden = false;
    const src = c.i || c.th;
    cbox.innerHTML = `<span class="lbl">Commander</span>
      ${src ? `<img alt="${esc(commander)}" src="${esc(src)}">` : ''}
      <span>${esc(commander)} <span class="ci">${esc(c.ci || 'colorless')}</span></span>`;
    cbox.onclick = () => openDetail(c);
  } else cbox.hidden = true;

  const m = mixCounts();
  el('bmix').innerHTML = Object.keys(ROLE_NAME).map(k =>
    `<span${deckFmt === 'cmd' && m[k] < CMD_TARGET[k] ? ' class="low"' : ''}>${ROLE_NAME[k]} <b>${m[k]}</b>${deckFmt === 'cmd' ? '/' + CMD_TARGET[k] : ''}</span>`).join('');

  list.innerHTML = '';
  const badN = Object.keys(currentDeck).filter(n => !allowedInDeck(n));
  const rb = el('removeBad');
  rb.hidden = !badN.length;
  rb.textContent = `Remove ${badN.length} card${badN.length === 1 ? '' : 's'} that aren't allowed`;
  if (!names.length && !basicsN.length) {
    list.innerHTML = '<div class="empty-deck">Pick a format, then click cards on the left to add them here. “Suggest cards” and “Add a starter base” help you get going.</div>';
  }
  names.sort((a, b) => a.localeCompare(b));
  names.forEach(n => {
    const c = BYNAME.get(n) || { n, q: 1 };
    const ok = allowedInDeck(n);
    const row = document.createElement('div');
    row.className = 'deckrow' + (ok ? '' : ' bad');
    if (!ok) row.title = deckFmt === 'cmd' ? 'Not allowed with this commander / in Commander' : `Not legal in ${FMT_NAME[deckFmt]}`;
    row.innerHTML = `
      <span class="nm" title="${esc(n)}">${esc(n)}</span>
      <span class="stepper">
        <button type="button" data-a="-1">−</button>
        <span class="n">${currentDeck[n]}</span>
        <button type="button" data-a="1">+</button>
      </span>`;
    row.querySelectorAll('button').forEach(btn =>
      btn.onclick = () => changeQty(n, parseInt(btn.dataset.a, 10)));
    if (currentDeck[n] >= capFor(c)) row.querySelectorAll('button[data-a="1"]').forEach(b => b.disabled = true);
    // hover to see the card, click the name to take one copy out
    const nm = row.querySelector('.nm');
    nm.title = `${n} \u2014 click to take ${currentDeck[n] > 1 ? 'one copy' : 'it'} out`;
    nm.onmouseenter = e => showHover(c, e);
    nm.onmousemove = e => moveHover(e);
    nm.onmouseleave = hideHover;
    nm.onclick = () => { hideHover(); changeQty(n, -1); };
    list.appendChild(row);
  });

  // basic lands: not tracked in the Collection, so add as many as you like
  const bb = el('bbasics');
  const cols = deckColors();
  const shown = BASICS.filter(b => (currentDeck[b] || 0) > 0 ||
    (b === 'Wastes' ? (deckFmt === 'cmd' && commander && !cols) : (cols === null || cols.includes(BASIC_CI[b]))));
  bb.innerHTML = '<div class="sg-mini">Basic lands</div>';
  shown.forEach(b => {
    const row = document.createElement('div'); row.className = 'deckrow' + (basicOk(b) ? '' : ' bad');
    if (!basicOk(b)) row.title = 'Outside your commander\u2019s colours';
    row.innerHTML = `<span class="nm">${b}</span><span class="stepper">
      <button type="button" data-a="-1">−</button><span class="n">${currentDeck[b] || 0}</span>
      <button type="button" data-a="1">+</button></span>`;
    row.querySelectorAll('button').forEach(btn => btn.onclick = () => changeQty(b, parseInt(btn.dataset.a, 10)));
    const art = BASIC_ART[b];
    if (art) { const nm = row.querySelector('.nm'); nm.onmouseenter = e => showHover(art, e); nm.onmousemove = moveHover; nm.onmouseleave = hideHover; }
    bb.append(row);
  });
}

/* ---- editing a My decks deck here: "Edit in Build a deck" loads it, Save sends the changes to its tab ---- */
let deckEdit = null;       // { sheet, site, base, cmdr0, prev }: base = the deck as last saved, prev = base before the last send
const draftKey = sheet => 'deckDraft:' + sheet;
const deckSig = (cards, cmdr) => JSON.stringify([cmdr || '', Object.entries(cards).filter(e => e[1] > 0).sort((a, b) => a[0] < b[0] ? -1 : 1)]);
function loadDraft(sheet) { try { return JSON.parse(localStorage.getItem(draftKey(sheet)) || 'null'); } catch (e) { return null; } }
function startDeckEdit(deck) {
  setMode('builder');
  // a deck you were making here and hadn't saved is kept under Saved decks
  if (!deckEdit && (commander || Object.keys(currentDeck).length)) {
    const same = Object.values(savedDecks).some(d => d && d.cards && deckSig(d.cards, d.cmdr) === deckSig(currentDeck, deckFmt === 'cmd' ? commander : ''));
    if (!same) {
      const t0 = (el('deckTitle').value || '').trim() || 'Untitled deck';
      let t = t0; for (let k = 2; savedDecks[t]; k++) t = `${t0} (${k})`;
      savedDecks[t] = { fmt: deckFmt, cmdr: deckFmt === 'cmd' ? commander : '', cards: { ...currentDeck } };
      saveStore(); renderSavedList();
    }
  }
  const info = deck.info || {};
  const cmdNames = String(info['Commander(s)'] || '').replace(/\s*\([^)]*\)/g, '').split('/').map(x => x.trim().toLowerCase()).filter(Boolean);
  const comp = String(info.Companion || '').split(/\s+\(|\s+[\u2014\u2013-]\s+/)[0].trim().toLowerCase();
  const nameOf = n => BYNAME.has(n) || isBasic(n) ? n : (BCARDS.find(c => frontLc(c.n) === frontLc(n)) || { n }).n;
  const base = {}; let cmdr = '';
  deck.main.forEach(c => {
    if (comp && frontLc(c.n) === comp) return;
    const n = nameOf(c.n);
    if (!cmdr && (cmdNames.includes(String(c.n).toLowerCase()) || cmdNames.includes(frontLc(c.n)))) { cmdr = n; return; }
    base[n] = (base[n] || 0) + c.q;
  });
  const site = deckSig(base, cmdr), d = loadDraft(deck.sheet);
  deckEdit = { sheet: deck.sheet, site, base: { ...base }, cmdr0: cmdr, prev: null };
  let cards = { ...base }, lead = cmdr;
  if (d && d.cards) {
    const unsent = deckSig(d.cards, d.cmdr) !== deckSig(d.base, d.cmdr0);
    if (d.site === site) { deckEdit.base = d.base; deckEdit.cmdr0 = d.cmdr0; deckEdit.prev = d.prev || null; }
    if (d.site === site || unsent) { cards = { ...d.cards }; lead = d.cmdr; }
    else if (deckSig(d.cards, d.cmdr) !== site) {      // the deck changed to something else since: keep your version under Saved decks
      savedDecks[`${deck.sheet} (earlier draft)`] = { fmt: cmdNames.length ? 'cmd' : '', cmdr: d.cmdr || '', cards: { ...d.cards } };
      saveStore(); renderSavedList();
    }
  }
  // swaps already waiting on the deck page come along
  const ed = editsFor(deck);
  Object.entries(ed.out).forEach(([n, q]) => { const k = nameOf(n); if (cards[k]) { cards[k] -= q; if (cards[k] <= 0) delete cards[k]; } });
  ed.add.forEach(a => { if (!cards[a.n]) cards[a.n] = 1; });
  ed.out = {}; ed.add = [];
  currentDeck = cards; commander = lead;
  deckFmt = cmdNames.length ? 'cmd' : /modern/i.test(deck.sheet) ? 'mod' : /standard/i.test(deck.sheet) ? 'std' : '';
  el('bfmt').value = deckFmt; el('bcmdrBtn').hidden = deckFmt !== 'cmd';
  pickingCmdr = false;
  el('deckTitle').value = deck.sheet;
  el('bsharedNote').hidden = true;
  setDeckTab(true);
  rememberEdit('builder');
  renderDeck(deck);
  window.scrollTo({ top: 0 });
}
function hasDraft(deck) {
  const d = loadDraft(deck.sheet);
  return !!(d && d.cards && (d.prev ? deckSig(d.cards, d.cmdr) !== deckSig(d.prev.base, d.prev.cmdr0) : deckSig(d.cards, d.cmdr) !== deckSig(d.base, d.cmdr0))
    && Object.entries(d.cards).some(([n, q]) => (deck.main.find(c => frontLc(c.n) === frontLc(n)) || { q: 0 }).q !== q)
    || (d && d.cards && deck.main.some(c => !Object.keys(d.cards).concat(d.cmdr || []).some(n => frontLc(n) === frontLc(c.n)) )));
}
// the whole deck as text, for pasting to Claude when GitHub won't let you in
function copyForClaude() {
  const names = Object.keys(currentDeck).sort((a, b) => a.localeCompare(b));
  const text = `Please save this as my ${deckEdit.sheet} deck:\n\n`
    + (deckFmt === 'cmd' && commander ? `Commander\n1 ${commander}\n\nDeck\n` : '') + names.map(n => `${currentDeck[n]} ${n}`).join('\n');
  const ok = () => alert('Copied. Paste it to Claude and it will save the deck for you.');
  if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(ok, () => prompt('Copy this list:', text));
  else prompt('Copy this list:', text);
}
function stopDeckEdit() {
  if (!deckEdit) return;
  const n = editChanges().length;
  if (n && !confirm(`Stop editing ${deckEdit.sheet}? Your unsaved changes stay on this device, so you can pick them up again from My decks.`)) return;
  deckEdit = null; currentDeck = {}; commander = '';
  pickingCmdr = false; el('deckTitle').value = 'Untitled deck';
  refreshBuilder();
  setMode('decks');
}
// [[sign, qty, name], ...] between the deck as last saved and the builder
function editChanges() {
  if (!deckEdit) return [];
  const sum = (cards, cmdr) => { const m = { ...cards }; if (cmdr) m[cmdr] = (m[cmdr] || 0) + 1; return m; };
  const a = sum(deckEdit.base, deckEdit.cmdr0), b = sum(currentDeck, deckFmt === 'cmd' ? commander : '');
  const out = [];
  Object.keys(a).forEach(n => { const k = a[n] - (b[n] || 0); if (k > 0) out.push(['-', k, n]); });
  Object.keys(b).forEach(n => { const k = b[n] - (a[n] || 0); if (k > 0) out.push(['+', k, n]); });
  return out;
}
// which of your copies goes in: a loose one first, then one from a precon, then one shared with another built deck
function bestCopy(name, sheet) {
  const deck = DECKS.find(d => d.sheet === sheet), cur = deck && deck.main.find(c => frontLc(c.n) === frontLc(name));
  if (cur && cur.s && cur.cn) return { s: String(cur.s).split(',')[0].trim(), cn: String(cur.cn).split(',')[0].trim() };
  const rank = p => { const w = copySource(name, p.s, p.cn, sheet); return /^another deck/.test(w) ? 2 : / precon$/.test(w) ? 1 : 0; };
  return ownedPrintings(name).map((p, i) => ({ p, k: rank(p), i })).sort((x, y) => x.k - y.k || x.i - y.i).map(x => x.p)[0] || null;
}
function sendDeckEdit() {
  const ch = editChanges();
  if (!ch.length) { alert('Nothing has changed yet.'); return; }
  const lead = deckFmt === 'cmd' ? commander : '';
  const lines = ch.map(([sg, q, n]) => {
    if (sg === '-') return `- out: ${q} ${n}`;
    const p = isBasic(n) ? null : bestCopy(n, deckEdit.sheet);
    return `- in: ${q} ${n}${p ? ` [${p.s} ${p.cn}]` : ''}`;
  });
  if (lead && lead !== deckEdit.cmdr0) lines.push(`- commander: ${lead}`);
  const body = `Changes to ${deckEdit.sheet}:\n\n${lines.join('\n')}\n`;
  const url = `https://github.com/${REPO}/issues/new?title=${encodeURIComponent('Deck edit: ' + deckEdit.sheet)}&body=${encodeURIComponent(body)}`;
  if (url.length > 7800) { alert('That\u2019s too many changes for one save. Undo some, save, then make the rest.'); return; }
  window.open(url, '_blank');
  deckEdit.prev = { base: deckEdit.base, cmdr0: deckEdit.cmdr0 };
  deckEdit.base = { ...currentDeck }; deckEdit.cmdr0 = lead;
  renderEditNote();
}
function renderEditNote() {
  const box = el('beditNote'), on = !!deckEdit;
  box.hidden = !on;
  el('saveDeck').textContent = on ? 'Save to My decks' : 'Save';
  el('clearDeck').textContent = on ? 'Stop editing' : 'Clear';
  el('bsaveHint').textContent = on ? '' : 'Save keeps this deck in this browser only. It isn\u2019t added to My decks.';
  if (!on) return;
  try { localStorage.setItem(draftKey(deckEdit.sheet), JSON.stringify({ site: deckEdit.site, base: deckEdit.base, cmdr0: deckEdit.cmdr0, prev: deckEdit.prev, cards: currentDeck, cmdr: commander })); } catch (e) {}
  const ch = editChanges(), n = ch.reduce((t, c) => t + c[1], 0);
  box.innerHTML = `<div>Editing <b>${esc(deckEdit.sheet)}</b>${n ? ` \u00b7 ${n} unsaved change${n === 1 ? '' : 's'}` : ''}</div>
    <div class="pr-sub">${n ? 'Save opens GitHub with your changes filled in. Tap Create there and the deck updates in a few minutes. Until then your changes are kept on this device.'
      : deckEdit.prev ? 'Waiting for GitHub: the deck is only saved once you tap Create there. If that didn\u2019t work, use Send again, or Copy for Claude. Your changes are kept on this device.'
      : 'Tap Add cards to put cards in. In the deck grid, tap a card to take it out.'}</div>`;
  const acts = document.createElement('div'); acts.className = 'deck-actions';
  const btn = (t, f, c) => { const b = document.createElement('button'); b.type = 'button'; b.className = 'btn' + (c || ''); b.textContent = t; b.onclick = f; acts.append(b); };
  if (n) btn('Save to My decks', sendDeckEdit, ' primary');
  if (n) btn('Undo changes', () => {
    if (!confirm('Throw away your unsaved changes?')) return;
    currentDeck = { ...deckEdit.base }; commander = deckEdit.cmdr0; refreshBuilder();
  });
  if (!n && deckEdit.prev) btn('Send again', () => { deckEdit.base = deckEdit.prev.base; deckEdit.cmdr0 = deckEdit.prev.cmdr0; sendDeckEdit(); });
  if (n || deckEdit.prev) btn('Copy for Claude', copyForClaude);
  btn('Back to My decks', () => { renderDeck(CURRENT_DECK); setMode('decks'); });
  box.append(acts);
}

function saveCurrentDeck() {
  const title = (el('deckTitle').value || 'Untitled deck').trim() || 'Untitled deck';
  if (!Object.keys(currentDeck).length && !commander) { alert('Add some cards first.'); return; }
  savedDecks[title] = { fmt: deckFmt, cmdr: deckFmt === 'cmd' ? commander : '', cards: { ...currentDeck } };
  saveStore();
  renderSavedList();
}

function loadSavedDeck(title) {
  deckEdit = null;
  const d = savedDecks[title] || {};
  const isNew = d && typeof d.cards === 'object';
  currentDeck = { ...(isNew ? d.cards : d) };
  deckFmt = isNew ? (d.fmt || '') : '';
  commander = isNew ? (d.cmdr || '') : '';
  el('bfmt').value = deckFmt; el('bcmdrBtn').hidden = deckFmt !== 'cmd';
  pickingCmdr = deckFmt === 'cmd' && !commander;
  el('deckTitle').value = title;
  el('bsharedNote').hidden = true;
  refreshBuilder();
}

function deleteSavedDeck(title) {
  if (!confirm(`Delete "${title}"?`)) return;
  delete savedDecks[title];
  saveStore();
  renderSavedList();
}

function renderSavedList() {
  const wrap = el('savedList');
  const titles = Object.keys(savedDecks);
  if (!titles.length) { wrap.innerHTML = ''; return; }
  wrap.innerHTML = '<h3 style="font-weight:400;font-size:.95rem;margin:0 0 .5rem;">Saved decks</h3>';
  titles.sort().forEach(title => {
    const d = savedDecks[title];
    const cards = d && typeof d.cards === 'object' ? d.cards : d;
    const count = Object.values(cards).reduce((a, b) => a + b, 0) + (d && d.cmdr ? 1 : 0);
    const fmt = d && d.fmt ? ' · ' + FMT_NAME[d.fmt] : '';
    const row = document.createElement('div');
    row.className = 'saved-row';
    row.innerHTML = `<span class="nm">${esc(title)} <span style="color:var(--text-dim)">(${count}${fmt})</span></span>
      <button class="link-btn" type="button" data-act="load">load</button>
      <button class="link-btn" type="button" data-act="del">delete</button>`;
    row.querySelector('[data-act="load"]').onclick = () => loadSavedDeck(title);
    row.querySelector('[data-act="del"]').onclick = () => deleteSavedDeck(title);
    wrap.appendChild(row);
  });
}

/* ---- Export for Excel: a CSV laid out like the deck tabs in mtg_collection.xlsx ---- */
function exportForExcel() {
  const title = (el('deckTitle').value || 'Untitled deck').trim() || 'Untitled deck';
  if (!Object.keys(currentDeck).length && !commander) { alert('Add some cards first.'); return; }
  const q = v => { const t = String(v ?? ''); return /[",\n]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t; };
  const legality = c => c.std ? 'Standard' : (c.mod ? 'Modern' : 'Casual');
  const rows = [['Qty','Card','Set','Collector #','Color','Mana','Rarity','Type','Legality','Category']];
  const line = (qty, n, cat) => {
    const c = BYNAME.get(n);
    if (!c) { rows.push([qty, n, '', '', BASIC_CI[n] !== undefined ? 'Land' : '', '', isBasic(n) ? 'Common' : '', isBasic(n) ? 'Basic Land' : '', '', cat]); return; }
    rows.push([qty, n, c.s, c.cn, c.c, c.m, c.r, c.t, legality(c), cat]);
  };
  if (deckFmt === 'cmd' && commander) line(1, commander, 'Commander');
  const byCat = n => { if (isBasic(n)) return 'Lands'; const c = BYNAME.get(n); return c ? bucketOf(c) : 'Other'; };
  Object.keys(currentDeck)
    .sort((a, b) => byCat(a).localeCompare(byCat(b)) || a.localeCompare(b))
    .forEach(n => line(currentDeck[n], n, byCat(n)));
  const total = Object.values(currentDeck).reduce((s, v) => s + v, 0) + (deckFmt === 'cmd' && commander ? 1 : 0);
  const meta = [['Deck', title], ['Format', FMT_NAME[deckFmt] || 'Any'], ['Commander', deckFmt === 'cmd' ? commander : ''],
                ['Cards', total], ['Exported', new Date().toISOString().slice(0, 10)], []];
  const csv = '\ufeff' + meta.concat(rows).map(r => r.map(q).join(',')).join('\r\n');
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
  a.download = title.replace(/[^A-Za-z0-9 _.-]+/g, '').trim().replace(/\s+/g, '_') + '_deck.csv';
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}
function bucketOf(c) {
  const t = frontType(c);
  for (const [needle, label] of [['Land','Lands'],['Creature','Creatures'],['Planeswalker','Planeswalkers'],['Instant','Instants'],
                                 ['Sorcery','Sorceries'],['Artifact','Artifacts'],['Enchantment','Enchantments'],['Battle','Battles']])
    if (t.includes(needle)) return label;
  return 'Other';
}

function exportCurrentDeck() {
  const names = Object.keys(currentDeck).sort((a, b) => a.localeCompare(b));
  let text = names.map(n => `${currentDeck[n]} ${n}`).join('\n');
  if (deckFmt === 'cmd' && commander) text = `Commander\n1 ${commander}\n\nDeck\n` + text;
  if (!text) { alert('Nothing to copy yet.'); return; }
  navigator.clipboard?.writeText(text).then(
    () => alert('Deck list copied to your clipboard.'),
    () => prompt('Copy this list:', text)
  ) ?? prompt('Copy this list:', text);
}

/* ---- Share: the whole deck travels inside the link (#deck=...), nothing is stored online ---- */
const SITE_URL = __SITE_URL__;
const b64u = bytes => { let s = ''; bytes.forEach(b => s += String.fromCharCode(b));
  return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); };
const unb64u = str => { const s = atob(str.replace(/-/g, '+').replace(/_/g, '/'));
  return Uint8Array.from(s, ch => ch.charCodeAt(0)); };
async function packDeck(obj) {
  const raw = new TextEncoder().encode(JSON.stringify(obj));
  if (typeof CompressionStream === 'function') {
    try {
      const z = await new Response(new Blob([raw]).stream().pipeThrough(new CompressionStream('deflate-raw'))).arrayBuffer();
      return 'z' + b64u(new Uint8Array(z));
    } catch (e) { /* fall through to plain */ }
  }
  return 'j' + b64u(raw);
}
async function unpackDeck(code) {
  const kind = code[0], bytes = unb64u(code.slice(1));
  let text;
  if (kind === 'z') text = await new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
  else text = new TextDecoder().decode(bytes);
  return JSON.parse(text);
}
function baseUrl() {
  // opened from the PC's own copy: share the website address instead of a file path
  return location.protocol === 'file:' ? SITE_URL : location.href.split('#')[0];
}
async function shareCurrentDeck() {
  const title = (el('deckTitle').value || 'Untitled deck').trim() || 'Untitled deck';
  if (!Object.keys(currentDeck).length && !commander) { alert('Add some cards first.'); return; }
  const code = await packDeck({ t: title, f: deckFmt, c: deckFmt === 'cmd' ? commander : '', d: currentDeck });
  const url = baseUrl() + '#deck=' + code;
  if (navigator.share && /Mobi|Android|iPhone|iPad/i.test(navigator.userAgent)) {
    try { await navigator.share({ title: title, text: title + ' \u2014 deck list', url }); return; }
    catch (e) { if (e && e.name === 'AbortError') return; }
  }
  try { await navigator.clipboard.writeText(url); alert('Link copied. Anyone who opens it sees this deck (a copy; your saved decks are not changed).'); }
  catch (e) { prompt('Copy this link:', url); }
}
async function openSharedDeck() {
  const m = location.hash.match(/^#deck=([A-Za-z0-9_-]+)$/);
  if (!m) return;
  let d;
  try { d = await unpackDeck(m[1]); } catch (e) { alert("That deck link looks broken or incomplete."); return; }
  setMode('builder');
  deckEdit = null;
  currentDeck = {};
  Object.entries(d.d || {}).forEach(([n, q]) => { const k = parseInt(q, 10); if (n && k > 0) currentDeck[n] = k; });
  deckFmt = ['cmd', 'std', 'mod'].includes(d.f) ? d.f : '';
  commander = deckFmt === 'cmd' ? (d.c || '') : '';
  el('bfmt').value = deckFmt; el('bcmdrBtn').hidden = deckFmt !== 'cmd';
  pickingCmdr = false;
  el('deckTitle').value = d.t || 'Shared deck';
  const missing = Object.keys(currentDeck).concat(commander ? [commander] : []).filter(n => !isBasic(n) && !BYNAME.has(n));
  const note = el('bsharedNote');
  note.hidden = false;
  note.textContent = 'Shared deck: \u201c' + (d.t || 'Shared deck') + '\u201d. This is your own copy \u2014 press Save to keep it in this browser.'
    + (missing.length ? ' ' + missing.length + ' card' + (missing.length === 1 ? ' isn\u2019t' : 's aren\u2019t') + ' in this collection: ' + missing.join(', ') + '.' : '');
  setDeckTab(true);
  history.replaceState(null, '', location.pathname + location.search);   // clean address bar; the deck stays loaded
}
window.addEventListener('hashchange', openSharedDeck);
// the page was refreshed while you were editing a deck: open it again with your changes
(() => {
  let sheet = null;
  try { sheet = localStorage.getItem('deckEditing'); } catch (e) {}
  const deck = sheet && !location.hash && DECKS.find(d => d.sheet === sheet);
  if (!deck) return;
  setTimeout(() => {            // once the rest of the page has loaded
    setMode('decks');
    el('deckPicker').value = DECKS.indexOf(deck);
    startDeckEdit(deck);
  }, 0);
})();
openSharedDeck();

/* ---- phone app: works offline once it has been opened online ---- */
if ('serviceWorker' in navigator && window.isSecureContext && location.protocol !== 'file:') {
  navigator.serviceWorker.register('sw.js').catch(() => {});
}

/* ============================== prices ============================== */
let pricesBuilt = false, PH = null, PR_ENTRIES = null;
const money = v => (v < 0 ? '-' : '') + '$' + Math.abs(v).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const signed = v => (v > 0 ? '+' : '') + money(v);
const pctTxt = v => (v > 0 ? '+' : '') + (v * 100).toFixed(v > -0.1 && v < 0.1 ? 1 : 0) + '%';
function phPrice(k, i) { const row = PH.p[i]; const v = row && k < row.length ? row[k] : null; return v == null ? null : v / 100; }
function phStart(days) {
  const last = PH.dates.length - 1;
  if (!days) return 0;
  const end = new Date(PH.dates[last] + 'T00:00:00Z');
  const want = new Date(end.getTime() - days * 86400000).toISOString().slice(0, 10);
  let i = last;
  while (i > 0 && PH.dates[i - 1] >= want) i--;
  if (PH.dates[i] > want && i > 0) i--;
  return Math.max(0, Math.min(i, last - 1));
}
function sparkSvg(vals, w, h, cls) {
  const pts = vals.map((v, i) => [i, v]).filter(p => p[1] != null);
  if (pts.length < 2) return '';
  const lo = Math.min(...pts.map(p => p[1])), hi = Math.max(...pts.map(p => p[1])), span = hi - lo || 1, n = vals.length - 1 || 1;
  const d = pts.map(([i, v]) => `${(i / n * (w - 2) + 1).toFixed(1)},${(h - 2 - (v - lo) / span * (h - 4)).toFixed(1)}`).join(' ');
  return `<svg class="${cls || ''}" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" preserveAspectRatio="none"><polyline fill="none" stroke="currentColor" stroke-width="1.5" points="${d}"/></svg>`;
}
async function initPrices() {
  pricesBuilt = true;
  el('prBody').innerHTML = '<div class="empty">Loading price history&hellip;</div>';
  try {
    const r = await fetch('prices_history.json', { cache: 'no-cache' });
    if (!r.ok) throw new Error(r.status);
    PH = await r.json();
  } catch (e) {
    el('prBody').innerHTML = '<div class="empty"><b>No price history here.</b>The history is kept on the website: open the Prices tab at ' + esc(SITE_URL) + '</div>';
    return;
  }
  // which of your cards each tracked printing is (copies summed when two rows share a printing)
  const pos = new Map(PH.keys.map((k, i) => [k, i]));
  const byKey = new Map();
  CARDS.forEach(c => {
    const key = String(c.s || '').toUpperCase() + ' ' + String(c.cn || '').split(',')[0].trim();
    if (!pos.has(key)) return;
    const e = byKey.get(key);
    if (e) e.q += c.q; else byKey.set(key, { key, k: pos.get(key), c, q: c.q });
  });
  PR_ENTRIES = [...byKey.values()];
  ['prPeriod', 'prSort', 'prMin'].forEach(id => el(id).onchange = renderPrices);
  let t; el('prQ').oninput = () => { clearTimeout(t); t = setTimeout(renderPrices, 140); };
  renderPrices();
}
function renderPrices() {
  const last = PH.dates.length - 1;
  const days = parseInt(el('prPeriod').value, 10);
  const a = phStart(days), b = last;
  const fmtDate = d => new Date(d + 'T00:00:00Z').toLocaleDateString(undefined, { month: 'short', day: 'numeric', year: 'numeric', timeZone: 'UTC' });
  // collection value per day (a printing missing a price that day keeps its last known price)
  const lastKnown = new Map(), totals = PH.dates.map((_, i) => {
    let sum = 0;
    PR_ENTRIES.forEach(e => { const v = phPrice(e.k, i); if (v != null) lastKnown.set(e.k, v); sum += (lastKnown.get(e.k) || 0) * e.q; });
    return sum;
  });
  const chg = totals[b] - totals[a];
  el('prBlurb').innerHTML = last < 1
    ? `Tracking began <b>${fmtDate(PH.dates[0])}</b>. A new snapshot of every printing you own is taken once a day, so changes show up from tomorrow.`
    : `Daily snapshots of every printing you own, ${fmtDate(PH.dates[0])} to ${fmtDate(PH.dates[last])}. Foils are tracked at the foil price. Prices are TCGplayer market prices via Scryfall.`;
  el('prChart').innerHTML = `<div class="pr-chart"><span class="pr-sub">Collection value</span><br>
    <span class="big">${money(totals[b])}</span>${last >= 1 ? `<span class="chg ${chg >= 0 ? 'up' : 'down'}">${signed(chg)} (${pctTxt(totals[a] ? chg / totals[a] : 0)}) since ${fmtDate(PH.dates[a])}</span>` : ''}
    ${last >= 1 ? `<span class="${chg >= 0 ? 'up' : 'down'}">${sparkSvg(totals.slice(a, b + 1), 600, 140)}</span>` : ''}</div>`;
  if (last < 1) { el('prBody').innerHTML = ''; return; }

  const min = parseFloat(el('prMin').value), sort = el('prSort').value;
  const terms = parseQuery(el('prQ').value);
  const rows = [];
  PR_ENTRIES.forEach(e => {
    const p0 = phPrice(e.k, a), p1 = phPrice(e.k, b);
    if (p0 == null || p1 == null || Math.max(p0, p1) < min) return;
    if (terms.length && !matches(e.c, terms)) return;
    const d = p1 - p0;
    rows.push({ e, p0, p1, d, pct: p0 ? d / p0 : 0, val: d * e.q });
  });
  const key = sort === 'usd' ? 'd' : (sort === 'val' ? 'val' : 'pct');
  const up = rows.filter(r => r.d > 0).sort((x, y) => y[key] - x[key]).slice(0, 30);
  const down = rows.filter(r => r.d < 0).sort((x, y) => x[key] - y[key]).slice(0, 30);
  const col = (title, cls, list) => {
    const wrap = document.createElement('div');
    wrap.innerHTML = `<h3 class="pr-h ${cls}">${title} <span class="pr-sub">(${list.length})</span></h3>`;
    if (!list.length) wrap.innerHTML += '<div class="empty-deck">None in this period.</div>';
    list.forEach(r => {
      const c = r.e.c, row = document.createElement('div');
      row.className = 'pr-row';
      const series = PH.dates.slice(a, b + 1).map((_, i) => phPrice(r.e.k, a + i));
      row.innerHTML = `${c.th || c.i ? `<img loading="lazy" alt="" src="${esc(c.th || c.i)}">` : '<span class="pr-ph"></span>'}
        <div><div class="pr-nm" title="${esc(c.n)}">${esc(c.n)}</div>
          <div class="pr-sub">${esc(r.e.key)} &middot; ${r.e.q} cop${r.e.q === 1 ? 'y' : 'ies'}${r.e.q > 1 ? ' &middot; ' + signed(r.val) + ' total' : ''}</div></div>
        <div class="pr-num"><span class="${cls}">${pctTxt(r.pct)}</span> ${signed(r.d)}
          <small>${money(r.p0)} &rarr; ${money(r.p1)}</small>
          <span class="pr-spark ${cls}">${sparkSvg(series, 90, 22)}</span></div>`;
      row.onclick = () => openDetail(c);
      wrap.append(row);
    });
    return wrap;
  };
  const body = el('prBody');
  body.innerHTML = '';
  const cols = document.createElement('div'); cols.className = 'pr-cols';
  cols.append(col('Biggest gains', 'up', up), col('Biggest drops', 'down', down));
  body.append(cols);
}

/* ============================== do I own this? ============================== */
let checkBuilt = false, CARD_INDEX = null;
const REPO = (() => { const m = SITE_URL.match(/^https:\/\/([^.]+)\.github\.io\/([^/]+)/); return m ? m[1] + '/' + m[2] : ''; })();
const lc = x => straight(x).toLowerCase().replace(/\s+/g, ' ').trim();
const frontLc = x => lc(String(x || '').split(' // ')[0]);
function initCheck() {
  checkBuilt = true;
  el('ckGo').onclick = runCheck;
  el('ckClear').onclick = () => { el('ckIn').value = ''; el('ckOut').innerHTML = ''; el('ckIn').focus(); };
}
function loadCardIndex() {
  if (CARD_INDEX) return Promise.resolve(CARD_INDEX);
  return fetch('cardindex.json').then(r => r.ok ? r.json() : null).catch(() => null).then(j => {
    const idx = { byName: new Map(), digital: new Set(), ok: !!j };
    if (j) {
      Object.entries(j.p).forEach(([n, v]) => {
        idx.byName.set(lc(n), { n, cents: v[0], s: v[1], cn: v[2] });
        if (n.includes(' // ')) { const f = frontLc(n); if (!idx.byName.has(f)) idx.byName.set(f, { n, cents: v[0], s: v[1], cn: v[2] }); }
      });
      (j.d || []).forEach(n => { idx.digital.add(lc(n)); if (n.includes(' // ')) idx.digital.add(frontLc(n)); });
    }
    return (CARD_INDEX = idx);
  });
}
function parseList(text) {
  const SKIP = /^(deck|main ?deck|mainboard|sideboard|side ?board|commander|companion|maybeboard|considering|about|name\b.*|tokens?)\s*:?\s*$/i;
  const out = new Map();
  let inSide = false;
  String(text || '').split(/\r?\n/).forEach(raw => {
    let line = raw.trim();
    if (!line || line.startsWith('//') || /^#/.test(line)) return;
    if (/^side ?board\s*:?$/i.test(line)) inSide = true;
    if (SKIP.test(line)) return;
    line = line.replace(/^SB:\s*/i, '').replace(/\s+\*[A-Z]+\*.*$/, '').replace(/\s+#.*$/, '').replace(/\s+\^.*$/, '');
    const m = line.match(/^(\d+)\s*x?\s+(.+)$/i);
    let qty = 1, rest = line;
    if (m) { qty = parseInt(m[1], 10); rest = m[2]; }
    // "(SET) 123" or "[SET] 123" printing info
    let set = '', num = '';
    const pm = rest.match(/^(.*?)\s+[([]([A-Za-z0-9]{2,6})[)\]]\s*([\w★\-]+)?\s*$/);
    if (pm) { rest = pm[1]; set = pm[2].toUpperCase(); num = pm[3] || ''; }
    const name = rest.replace(/\s+\/\/\/\s+/g, ' // ').trim();   // Arena writes split cards with ///
    if (!name) return;
    const key = lc(name);
    const e = out.get(key) || { name, qty: 0, set, num };
    e.qty += qty;
    out.set(key, e);
  });
  return [...out.values()];
}
function ownedInfo(name) {
  const f = frontLc(name);
  const rows = CARDS.filter(x => frontLc(x.n) === f);
  if (!rows.length) return null;
  const parts = [];
  if (BINDER && BINDER.pages) BINDER.pages.forEach(pg => pg.s.forEach((i, k) => {
    if (i >= 0 && frontLc(BINDER.cards[i].n) === f) parts.push(`binder p${pg.pg} #${k + 1}`);
  }));
  DECKS.forEach(d => {
    if (deckKind(d) && [...(d.main || []), ...(d.side || [])].some(x => frontLc(x.n) === f)) parts.push(d.sheet);
  });
  const secs = [...new Set(rows.flatMap(x => x.ph || []))].map(x => SECTION_NAME[x] || x);
  if (secs.length) parts.push('box: ' + secs.join(', '));
  return { card: rows[0], q: rows.reduce((s, x) => s + x.q, 0), where: parts.join(' \u00b7 ') };
}
/* every paper printing of a card, live from Scryfall, to pick one for the want list */
async function openPrintings(name, current, onDone) {
  const dlgP = el('prints'), grid = el('ppGrid');
  const keyOf = x => `${x.set}|${x.num}|${x.foil ? 1 : 0}`;
  const chosen = new Map((current || []).map(x => [keyOf(x), x]));
  const doneBtn = el('ppDone'); doneBtn.style.display = '';
  el('ppBack').style.display = 'none';
  if (el('ppSearch')) el('ppSearch').style.display = 'none';
  if (el('ppFilters')) el('ppFilters').style.display = 'none';
  const label = () => { doneBtn.textContent = chosen.size ? `Done \u2014 ${chosen.size} chosen` : 'Done (track the cheapest)'; };
  label();
  doneBtn.onclick = () => { onDone([...chosen.values()]); dlgP.close(); };
  el('ppTitle').textContent = name;
  el('ppNote').textContent = 'Loading printings\u2026';
  grid.innerHTML = '';
  dlgP.showModal();
  let cards = [];
  try {
    let url = 'https://api.scryfall.com/cards/search?unique=prints&order=released&dir=desc&q=' + encodeURIComponent(`!"${name}" game:paper`);
    for (let page = 0; url && page < 4; page++) {
      const j = await (await fetch(url)).json();
      if (j.object === 'error') throw new Error(j.details);
      cards = cards.concat(j.data || []);
      url = j.has_more ? j.next_page : null;
    }
  } catch (e) {
    el('ppNote').textContent = 'Couldn\u2019t load printings from Scryfall right now. Try again in a moment.';
    return;
  }
  el('ppNote').textContent = `${cards.length} printing${cards.length === 1 ? '' : 's'}, newest first. Tap the prices of every printing you'd buy (foil ones are rainbow), then Done. Each one is tracked separately.`;
  cards.forEach(c => {
    const im = c.image_uris || (c.card_faces && c.card_faces[0] && c.card_faces[0].image_uris) || {};
    const fig = document.createElement('figure'); fig.className = 'card';
    fig.innerHTML = `<div class="fwrap"><div class="frame">${im.normal ? `<img loading="lazy" alt="" src="${esc(im.normal)}">` : `<div class="noimg">${esc(c.name)}</div>`}</div></div>
      <div class="pp-cap"><b>${esc(c.set_name)}</b><br>${esc(String(c.set).toUpperCase())} #${esc(c.collector_number)} &middot; ${esc((c.released_at || '').slice(0, 4))}${c.promo ? ' &middot; promo' : ''}</div>`;
    const btns = document.createElement('div'); btns.className = 'pp-btns';
    const pr = c.prices || {}, fin = c.finishes || [];
    const opts = [];
    if (fin.includes('nonfoil')) opts.push({ foil: false, price: pr.usd ? +pr.usd : null, label: pr.usd ? '$' + (+pr.usd).toFixed(2) : 'regular' });
    if (fin.includes('foil')) opts.push({ foil: true, price: pr.usd_foil ? +pr.usd_foil : null, label: (pr.usd_foil ? '$' + (+pr.usd_foil).toFixed(2) : '') + ' foil' });
    if (fin.includes('etched') && !fin.includes('foil')) opts.push({ foil: true, price: pr.usd_etched ? +pr.usd_etched : null, label: (pr.usd_etched ? '$' + (+pr.usd_etched).toFixed(2) : '') + ' etched' });
    opts.forEach(o => {
      const b = document.createElement('button'); b.type = 'button'; b.textContent = o.label.trim();
      if (o.foil) b.className = 'foil';
      const sel = { set: String(c.set).toUpperCase(), setName: c.set_name, num: c.collector_number, foil: o.foil, price: o.price, img: im.small || im.normal || '' };
      const k = keyOf(sel);
      const mark = () => { b.classList.toggle('on', chosen.has(k)); b.textContent = (chosen.has(k) ? '\u2713 ' : '') + o.label.trim(); };
      b.onclick = () => { if (chosen.has(k)) chosen.delete(k); else chosen.set(k, sel); mark(); label(); };
      mark();
      btns.append(b);
    });
    fig.append(btns);
    grid.append(fig);
  });
}
el('closePrints').onclick = () => el('prints').close();
el('prints').onclick = e => { if (e.target === el('prints')) el('prints').close(); };

const scryImg = n => 'https://api.scryfall.com/cards/named?format=image&version=small&exact=' + encodeURIComponent(n);
async function runCheck() {
  const items = parseList(el('ckIn').value);
  const out = el('ckOut');
  if (!items.length) { out.innerHTML = '<div class="empty-deck">Paste a list first, one card per line.</div>'; return; }
  out.innerHTML = '<div class="empty-deck">Checking&hellip;</div>';
  const idx = await loadCardIndex();
  const have = [], short = [], missing = [], arena = [], basics = [], unknown = [];
  items.forEach(it => {
    const k = lc(it.name), f = frontLc(it.name);
    if (isBasic(it.name.replace(/ \/\/ .*/, ''))) { basics.push(it); return; }
    const own = ownedInfo(it.name);
    const known = idx.byName.get(k) || idx.byName.get(f);
    if (own) {
      const row = { it, own, known };
      (own.q >= it.qty ? have : short).push(row);
      return;
    }
    if (/^A-/.test(it.name) || (!known && (idx.digital.has(k) || idx.digital.has(f)))) { arena.push(it); return; }
    if (!known && idx.ok) { unknown.push(it); return; }
    missing.push({ it, known: known || { n: it.name, cents: null } });
  });
  const need = r => r.it.qty - (r.own ? r.own.q : 0);
  const priceOf = r => (r.known && r.known.cents != null ? r.known.cents / 100 : null);
  const buyRows = [...short, ...missing];
  const cost = buyRows.reduce((s, r) => s + (priceOf(r) || 0) * need(r), 0);
  const total = items.filter(it => !basics.includes(it) && !arena.includes(it)).reduce((s, it) => s + it.qty, 0);
  const ownedCopies = have.reduce((s, r) => s + r.it.qty, 0) + short.reduce((s, r) => s + r.own.q, 0);

  out.innerHTML = '';
  const sum = document.createElement('p'); sum.className = 'ck-sum';
  sum.innerHTML = `You own <b>${ownedCopies}</b> of <b>${total}</b> cards.`
    + (buyRows.length ? ` Missing <b>${buyRows.reduce((s, r) => s + need(r), 0)}</b>, about <b>${money(cost)}</b> at the cheapest printings.` : ' You have everything!')
    + (!idx.ok ? ' <span class="pr-sub">(Prices and Arena-only checks work on the website, not on the copy on your PC.)</span>' : '');
  out.append(sum);

  const section = (title, note, rows, render) => {
    if (!rows.length) return null;
    const h = document.createElement('h3'); h.className = 'ck-h';
    h.innerHTML = `${esc(title)} <span>(${rows.length})${note ? ' ' + esc(note) : ''}</span>`;
    out.append(h);
    const box = document.createElement('div');
    rows.forEach(r => box.append(render(r)));
    out.append(box);
    return box;
  };
  const thumb = (n, c) => {
    const src = c && (c.th || c.i) ? (c.th || c.i) : scryImg(n);
    const img = document.createElement('img'); img.loading = 'lazy'; img.alt = ''; img.src = src;
    img.onerror = () => { const ph = document.createElement('span'); ph.className = 'pr-ph'; img.replaceWith(ph); };
    if (c) img.onclick = () => openDetail(c);
    return img;
  };

  if (buyRows.length) {
    const h = document.createElement('h3'); h.className = 'ck-h';
    h.innerHTML = `To get <span>(${buyRows.length}) tick the ones to add to your want list; a target price is optional</span>`;
    out.append(h);
    const box = document.createElement('div');
    buyRows.forEach(r => {
      const row = document.createElement('div'); row.className = 'ck-row';
      const p = priceOf(r), n = need(r);
      const cb = document.createElement('input'); cb.type = 'checkbox'; cb.checked = true; cb.dataset.name = r.known && r.known.n ? r.known.n : r.it.name;
      const img = thumb(cb.dataset.name, r.own ? r.own.card : null);
      row.append(cb, img);
      const mid = document.createElement('div');
      mid.innerHTML = `<div class="pr-nm">${esc(cb.dataset.name)}</div>
        <div class="pr-sub">${r.own ? `have ${r.own.q} of ${r.it.qty} &middot; need ${n} more` : `need ${n}`}${r.own && r.own.where ? ' &middot; <span class="ck-loc">' + esc(r.own.where) + '</span>' : ''}</div>
        <div class="pr-sub ck-pick-l">Printing: cheapest</div>`;
      const pickBtn = document.createElement('button'); pickBtn.type = 'button'; pickBtn.className = 'link-btn ck-pick'; pickBtn.textContent = 'Choose printings';
      mid.append(pickBtn);
      const right = document.createElement('div'); right.className = 'pr-num';
      const priceBox = document.createElement('div');
      const showPrice = (pp, label) => { priceBox.innerHTML = pp != null ? `${money(pp)}${label ? ` <small>${esc(label)}</small>` : ''}${n > 1 ? `<small>${money(pp * n)} for ${n}</small>` : ''}` : '<small>no price</small>'; };
      showPrice(p, '');
      const tg = document.createElement('input'); tg.type = 'text'; tg.inputMode = 'decimal'; tg.className = 'ck-tg'; tg.placeholder = 'target $';
      cb.tg = tg;
      right.append(priceBox, tg);
      const picksBox = document.createElement('div'); picksBox.className = 'ck-picks';
      cb.sels = [];
      const renderPicks = () => {
        picksBox.innerHTML = '';
        const has = cb.sels.length > 0;
        mid.querySelector('.ck-pick-l').textContent = has ? `${cb.sels.length} printing${cb.sels.length === 1 ? '' : 's'} chosen, each tracked on its own` : 'Printing: cheapest';
        pickBtn.textContent = has ? 'Change printings' : 'Choose printings';
        tg.style.display = has ? 'none' : '';
        priceBox.style.display = has ? 'none' : '';
        if (has && cb.sels[0].img) img.src = cb.sels[0].img;
        cb.sels.forEach((sel, i) => {
          const line = document.createElement('div'); line.className = 'ck-sel';
          line.innerHTML = `<span class="ck-sel-t">${esc(sel.setName)} &middot; ${esc(sel.set)} #${esc(sel.num)}${sel.foil ? ' &middot; <b class="ck-foil">foil</b>' : ''}</span>
            <span class="ck-sel-p">${sel.price != null ? money(sel.price) : 'no price'}</span>`;
          const t2 = document.createElement('input'); t2.type = 'text'; t2.inputMode = 'decimal'; t2.className = 'ck-tg'; t2.placeholder = 'target $';
          t2.value = sel.tg || ''; t2.oninput = () => { sel.tg = t2.value; };
          const x = document.createElement('button'); x.type = 'button'; x.className = 'link-btn'; x.textContent = '\u2715'; x.title = 'Remove this printing';
          x.onclick = () => { cb.sels.splice(i, 1); renderPicks(); };
          line.append(t2, x);
          picksBox.append(line);
        });
      };
      pickBtn.onclick = () => openPrintings(cb.dataset.name, cb.sels, list => { cb.sels = list; renderPicks(); });
      row.append(mid, right);
      box.append(row);
      box.append(picksBox);
    });
    out.append(box);
    const bar = document.createElement('div'); bar.className = 'ck-bar';
    bar.innerHTML = `<button class="btn primary" type="button">Add ticked to want list</button><button class="btn" type="button">Copy missing list</button>`;
    const [addBtn, copyBtn] = bar.querySelectorAll('button');
    const ticked = () => [...box.querySelectorAll('input[type=checkbox]')].filter(x => x.checked);
    addBtn.onclick = () => {
      const t = ticked();
      if (!t.length) { alert('Tick at least one card.'); return; }
      const tgt = v => { const f = parseFloat(String(v || '').replace(/[^0-9.]/g, '')); return f > 0 ? ' @ $' + f.toFixed(2) : ''; };
      const lines = t.flatMap(x => x.sels && x.sels.length
        ? x.sels.map(sel => `- ${x.dataset.name} [${sel.set} ${sel.num}]${sel.foil ? ' foil' : ''}${tgt(sel.tg)}`)
        : ['- ' + x.dataset.name + tgt(x.tg.value)]);
      const body = 'Add these to my want list:\n\n' + lines.join('\n')
        + '\n\n(You can edit or delete lines before submitting. Add a target price with " @ $12" after a card name.)\n';
      const url = `https://github.com/${REPO}/issues/new?labels=&title=${encodeURIComponent('Want list: add ' + lines.length + ' printing' + (lines.length === 1 ? '' : 's') + ' of ' + t.length + ' card' + (t.length === 1 ? '' : 's'))}&body=${encodeURIComponent(body)}`;
      window.open(url, '_blank');
    };
    copyBtn.onclick = async () => {
      const text = buyRows.map(r => `${need(r)} ${r.known && r.known.n ? r.known.n : r.it.name}`).join('\n');
      try { await navigator.clipboard.writeText(text); copyBtn.textContent = 'Copied'; } catch (e) { prompt('Copy this list:', text); }
    };
    out.append(bar);
    const note = document.createElement('p'); note.className = 'pr-sub';
    note.textContent = 'Add to want list opens GitHub with the cards filled in. Tap Submit (signed in as you) and they\u2019re added to your Want List within a couple of minutes.';
    out.append(note);
  }
  section('You own', 'and where they are', have, r => {
    const row = document.createElement('div'); row.className = 'ck-row nobox';
    row.append(thumb(r.own.card.n, r.own.card));
    const mid = document.createElement('div');
    mid.innerHTML = `<div class="pr-nm">${esc(r.own.card.n)}</div><div class="pr-sub">need ${r.it.qty}, own ${r.own.q}${r.own.where ? ' &middot; <span class="ck-loc">' + esc(r.own.where) + '</span>' : ''}</div>`;
    const right = document.createElement('div'); right.className = 'pr-num';
    right.innerHTML = r.own.card.p ? money(r.own.card.p) : '';
    row.append(mid, right);
    return row;
  });
  const simple = (title, note, list, fmt) => {
    if (!list.length) return;
    const h = document.createElement('h3'); h.className = 'ck-h';
    h.innerHTML = `${esc(title)} <span>(${list.length})${note ? ' ' + esc(note) : ''}</span>`;
    const p = document.createElement('p'); p.className = 'ck-list'; p.textContent = list.map(fmt).join(', ');
    out.append(h, p);
  };
  simple('Arena-only, skipped', 'no paper version exists', arena, it => it.name);
  simple('Basic lands, skipped', '', basics, it => `${it.qty} ${it.name}`);
  simple("Didn't recognise", 'check the spelling', unknown, it => it.name);
}

/* ============================== want list ============================== */
let wantsBuilt = false;
// same colour order as the storage boxes and the binder
const WANT_COLORS = ['Red', 'Blue', 'Green', 'White', 'Black', 'Multi/Hybrid', 'Colorless', 'Lands'];
/* a card's colour comes from its (front) mana cost, as in the Collection sheet; lands are their own group */
function wantColor(w) {
  const front = v => String(v || '').split(' // ')[0];
  if (/\bLand\b/.test(front(w.t))) return 'Lands';
  const cols = [...new Set((front(w.m).match(/\{[^}]*\}/g) || []).join('').replace(/[^WUBRG]/g, ''))];
  if (cols.length > 1) return 'Multi/Hybrid';
  return { W: 'White', U: 'Blue', B: 'Black', R: 'Red', G: 'Green' }[cols[0]] || 'Colorless';
}
/* cards without a price always go last */
function wantSort(items, how) {
  const byName = (a, b) => a.w.n.localeCompare(b.w.n);
  if (how !== 'high' && how !== 'low') return [...items].sort((a, b) => (b.hit - a.hit) || byName(a, b));
  const dir = how === 'high' ? -1 : 1;
  return [...items].sort((a, b) => ((a.w.p == null) - (b.w.p == null)) || dir * ((a.w.p || 0) - (b.w.p || 0)) || byName(a, b));
}
async function initWants() {
  wantsBuilt = true;
  const body = el('wBody');
  if (!WANTS.length) {
    el('wBlurb').textContent = '';
    body.innerHTML = '<div class="empty"><b>Your want list is empty.</b>Tell Claude the cards you\u2019re hunting for (and a price you\u2019d pay) and they\u2019ll show up here.</div>';
    return;
  }
  let H = null;
  try { const r = await fetch('prices_history.json', { cache: 'no-cache' }); if (r.ok) H = await r.json(); } catch (e) {}
  const pos = H ? new Map(H.keys.map((k, i) => [k, i])) : new Map();
  const hits = WANTS.filter(w => w.tg != null && w.p != null && w.p <= w.tg).length;
  const pretty = WANTS.filter(w => w.ow && w.ow.length).length;
  const cost = WANTS.reduce((s, w) => s + (w.p || 0), 0);
  el('wBlurb').innerHTML = `<b>${WANTS.length}</b> card${WANTS.length === 1 ? '' : 's'} &middot; about <b>${money(cost)}</b> to buy one of each today`
    + (pretty ? ` &middot; <b>${pretty}</b> just for a prettier version` : '')
    + (hits ? ` &middot; <b class="up">${hits} at or below your target price</b>` : '')
    + `. When a card drops to your target, GitHub sends you a notification.`;
  body.innerHTML = '';
  // price history for each wanted printing
  const info = WANTS.map((w, idx) => {
    const k = pos.get(w.key + (w.fo ? ' foil' : ''));
    const series = H && k != null ? H.p.map(row => (row && k < row.length && row[k] != null) ? row[k] / 100 : null).slice(-60) : [];
    const pts = series.filter(v => v != null);
    // change over about the last week (or since tracking started, if that's shorter)
    const ref = pts.length > 1 ? pts[Math.max(0, pts.length - 8)] : null;
    const pct = (ref && w.p != null) ? (w.p - ref) / ref * 100 : null;
    const hit = w.tg != null && w.p != null && w.p <= w.tg;
    return { w, idx, series, pct, hit };
  });
  const tile = x => {
    const w = x.w;
    const c = Object.assign({ q: 0, r: '' }, w);
    const f = cardFigure(c, { qtyBadge: false, onClick: () => openDetail(Object.assign({ q: 0 }, w)) });
    f.classList.add('w-card');
    if (w.fo) f.classList.add('foil-art');
    const meta = f.querySelector('.meta');
    if (meta) meta.innerHTML = `<span class="w-line"><b>${w.p != null ? money(w.p) : 'no price'}</b>`
      + (x.pct != null && Math.abs(x.pct) >= 0.5 ? ` <span class="${x.pct < 0 ? 'up' : 'down'}">${x.pct < 0 ? '▼' : '▲'} ${Math.abs(x.pct).toFixed(0)}%</span>` : '')
      + `</span><span class="sub">${w.tg != null ? 'target ' + money(w.tg) : 'no target'} &middot; ${esc(w.s)} #${esc(w.cn)}${w.fo ? ' &middot; foil' : ''}</span>`;
    if (x.hit) { const b = document.createElement('span'); b.className = 'pend-tag in'; b.textContent = 'AT YOUR PRICE'; f.querySelector('.fwrap').append(b); }
    if (w.ow && w.ow.length) {               // already owned in another version: this one is just for looks
      const b = document.createElement('span'); b.className = 'pend-tag own'; b.textContent = '\u2728 PRETTY VERSION'; f.querySelector('.fwrap').append(b);
      if (meta) meta.insertAdjacentHTML('beforeend', `<span class="w-own">You have ${esc(w.ow.slice(0, 2).join(', '))}${w.ow.length > 2 ? ' +' + (w.ow.length - 2) + ' more' : ''}</span>`);
    }
    f.title = `${w.n}${w.nt ? ' — ' + w.nt : ''}${w.ad ? ' · wanted since ' + w.ad : ''}`;
    return f;
  };
  const section = (title, note, items, empty) => {
    const h = document.createElement('h3'); h.className = 'section-title'; h.textContent = title;
    body.append(h);
    if (note) { const p = document.createElement('p'); p.className = 'pr-sub'; p.textContent = note; body.append(p); }
    if (!items.length) { const e = document.createElement('p'); e.className = 'pr-sub'; e.textContent = empty; body.append(e); return; }
    const g = document.createElement('div'); g.className = 'grid w-grid';
    items.forEach(x => g.append(tile(x)));
    body.append(g);
  };
  const draw = () => {
    const how = el('wSort').value, byColor = el('wColor').checked;
    body.innerHTML = '';
    // the highlights only show in the normal view, so a sorted list starts right at the top
    if (how === 'name' && !byColor) {
      const drops = info.filter(x => x.pct != null && x.pct < -0.5).sort((a, b) => a.pct - b.pct).slice(0, 5);
      section('Biggest price drops', 'Over about the last week', drops,
        'No drops yet — prices are checked every day, so this fills in as they move.');
      const recent = [...info].sort((a, b) => (b.w.ad || '').localeCompare(a.w.ad || '') || b.idx - a.idx).slice(0, 5);
      section('Recently added', '', recent, '');
    }
    const all = wantSort(info, how);
    if (!byColor) { section(`All wanted cards (${all.length})`, '', all, ''); return; }
    WANT_COLORS.forEach(col => {
      const part = all.filter(x => wantColor(x.w) === col);
      if (part.length) section(`${col} (${part.length})`, '', part, '');
    });
  };
  el('wTools').hidden = false;
  el('wSort').onchange = draw;
  el('wColor').onchange = draw;
  draw();
}

/* ---- pending batches: new cards to check before they go into the collection ---- */
const PEND_COLORS = ['White', 'Blue', 'Black', 'Red', 'Green', 'Multi/Hybrid', 'Colorless'];
const PEND_RANK = { M: 0, R: 1, U: 2, C: 3 };
const pendRank = c => { const k = String(c.rl || c.r || '').trim().charAt(0).toUpperCase(); return k in PEND_RANK ? PEND_RANK[k] : 4; };
const pendStoreKey = b => 'pending:' + b.b;
function pendLoad(b) { try { return JSON.parse(localStorage.getItem(pendStoreKey(b)) || '{}') || {}; } catch (e) { return {}; } }
function pendSave(b, st) { try { localStorage.setItem(pendStoreKey(b), JSON.stringify(st)); } catch (e) {} }
function pendSortDesc() { try { return localStorage.getItem('pending:order') !== 'az'; } catch (e) { return true; } }

function renderPending(host) {
  if (!PENDING || !PENDING.length) return;
  PENDING.forEach(b => host.append(pendingBatch(b)));
}

function pendingBatch(b) {
  const box = document.createElement('section'); box.className = 'pend';
  let st = pendLoad(b);
  let desc = pendSortDesc();
  const cur = i => {                       // the card as it stands after the owner's fixes
    const c = b.cards[i], o = st[i] || {};
    return Object.assign({}, c, o.n ? { n: o.n } : {}, o.s ? { s: o.s, cn: o.cn } : {},
      o.i !== undefined ? { i: o.i, th: o.i } : {}, o.r ? { r: o.r, rl: o.r } : {},
      { q: o.q !== undefined ? o.q : c.q, fo: o.fo !== undefined ? o.fo : c.fo, changed: !!(o.s || o.n || (o.q !== undefined && o.q !== c.q) || (o.fo !== undefined && o.fo !== c.fo)) });
  };
  const draw = () => {
    const all = b.cards.map((c, i) => ({ i, c: cur(i) }));
    const total = all.reduce((s, x) => s + x.c.q, 0);
    const fixed = all.filter(x => x.c.changed).length;
    box.innerHTML = `<h3>Waiting for your check: ${esc(b.b)}</h3>
      <div class="pr-sub">${b.ad ? esc(b.ad) + ' &middot; ' : ''}${total} card${total === 1 ? '' : 's'}${fixed ? ` &middot; ${fixed} fixed` : ''} &middot; not in your collection yet.
      Check each picture against the card in your hand: use &minus; / + for the count, <b>Wrong card</b> to pick the right printing or card, then <b>Add to collection</b>.</div>`;
    const tools = document.createElement('div'); tools.className = 'pend-tools';
    const ord = document.createElement('button'); ord.className = 'btn'; ord.type = 'button';
    ord.textContent = desc ? 'Order: Mythic → Common, Z → A' : 'Order: Mythic → Common, A → Z';
    ord.onclick = () => { desc = !desc; try { localStorage.setItem('pending:order', desc ? 'za' : 'az'); } catch (e) {} draw(); };
    tools.append(ord);
    if (Object.keys(st).length) {
      const reset = document.createElement('button'); reset.className = 'btn danger'; reset.type = 'button'; reset.textContent = 'Undo all my fixes';
      reset.onclick = () => { if (confirm('Undo every fix in this batch?')) { st = {}; pendSave(b, st); draw(); } };
      tools.append(reset);
    }
    box.append(tools);
    PEND_COLORS.forEach(col => {
      // gold and hybrid cards share one row in the box, so they are one group here too
      const grp = x => /^Multi/i.test(x.c.c || '') ? 'Multi/Hybrid' : (x.c.c || 'Colorless');
      const list = all.filter(x => grp(x) === col || (col === 'Colorless' && !PEND_COLORS.includes(grp(x))));
      if (!list.length) return;
      list.sort((x, y) => pendRank(x.c) - pendRank(y.c) || (desc ? y.c.n.localeCompare(x.c.n) : x.c.n.localeCompare(y.c.n)));
      const h = document.createElement('div'); h.className = 'pend-group';
      h.textContent = `${col} · ${list.reduce((s, x) => s + x.c.q, 0)}`;
      box.append(h);
      const g = document.createElement('div'); g.className = 'grid small';
      list.forEach(({ i, c }) => g.append(pendingTile(b, i, c, st, draw)));
      box.append(g);
    });
    const foot = document.createElement('div'); foot.className = 'pend-foot';
    const add = document.createElement('button'); add.className = 'btn primary'; add.type = 'button';
    add.textContent = `Add ${total} card${total === 1 ? '' : 's'} to collection`;
    add.disabled = !total;
    add.onclick = () => pendingSubmit(b, all.map(x => x.c));
    foot.append(add);
    const note = document.createElement('span'); note.className = 'pr-sub';
    note.textContent = 'Opens a GitHub issue with the list; saving it adds the cards and rebuilds the site in a few minutes.';
    foot.append(note);
    box.append(foot);
  };
  draw();
  return box;
}

function pendingTile(b, i, c, st, redraw) {
  const fig = cardFigure(c, { qtyBadge: false, small: true, onClick: () => openDetail(c) });
  fig.classList.add('pend-card');
  if (c.changed) fig.classList.add('changed');
  if (!c.q) fig.classList.add('removed');
  const set = patch => { st[i] = Object.assign({}, st[i] || {}, patch); pendSave(b, st); redraw(); };
  const line = document.createElement('div'); line.className = 'pc-line';
  line.innerHTML = `${esc(c.n)}<br><small>${esc(c.s)} ${esc(c.cn)} &middot; ${esc((c.rl || c.r || '').charAt(0).toUpperCase())}${c.fo ? ' &middot; foil' : ''}</small>${c.changed ? ' <span class="pc-tag">fixed</span>' : ''}${c.nt && !/^foil/i.test(c.nt) && c.s === b.cards[i].s && c.cn === b.cards[i].cn ? `<br><small class="pc-tag">${esc(c.nt)}</small>` : ''}`;
  const ctl = document.createElement('div'); ctl.className = 'pc-ctl';
  const btn = (label, title, fn) => { const x = document.createElement('button'); x.type = 'button'; x.className = 'btn'; x.innerHTML = label; x.title = title; x.onclick = e => { e.stopPropagation(); fn(); }; return x; };
  const q = document.createElement('span'); q.className = 'pc-q'; q.textContent = c.q;
  ctl.append(btn('&minus;', 'One fewer', () => set({ q: Math.max(0, c.q - 1) })), q, btn('+', 'One more', () => set({ q: c.q + 1 })));
  const fl = document.createElement('label'); fl.className = 'pc-foil'; fl.title = 'Tick if this copy is foil';
  fl.innerHTML = `<input type="checkbox" ${c.fo ? 'checked' : ''}> Foil`;
  fl.onclick = e => e.stopPropagation();
  fl.querySelector('input').onchange = e => set({ fo: e.target.checked ? 1 : 0 });
  ctl.append(fl);
  ctl.append(btn('Wrong card', 'Pick the right printing or card', () => pendingFix(b, i, c, set)));
  fig.append(line, ctl);
  return fig;
}

function pendingFix(b, i, c, set) {
  let d = el('pendDlg');
  if (!d) { d = document.createElement('dialog'); d.id = 'pendDlg'; document.body.append(d); d.onclick = e => { if (e.target === d) d.close(); }; }
  const orig = b.cards[i];
  let pick = null;
  d.innerHTML = `<h3 style="margin-top:0">Fix: ${esc(c.n)} <small>(${esc(c.s)} ${esc(c.cn)})</small></h3>
    ${(orig.alt || []).length ? `<div class="pr-sub">Other printings of ${esc(orig.n)} &mdash; tap the one you have:</div><div class="alts"></div>` : ''}
    <div class="pr-sub">Or a different card: type its set and number (e.g. <b>MIC 24</b>) or its name.</div>
    <div class="look"><input type="text" id="pdIn" placeholder="SET number, or card name" autocomplete="off"><button class="btn" type="button" id="pdGo">Look up</button></div>
    <div class="prev" id="pdPrev"></div>
    <label style="display:block;margin-top:.6rem"><input type="checkbox" id="pdFoil" ${c.fo ? 'checked' : ''}> Foil</label>
    <div class="pend-foot"><button class="btn primary" type="button" id="pdUse" disabled>Use this card</button>
      ${st_has(b, i) ? '<button class="btn" type="button" id="pdBack">Back to what I sent</button>' : ''}
      <button class="btn" type="button" id="pdCancel">Cancel</button></div>`;
  const prev = d.querySelector('#pdPrev'), use = d.querySelector('#pdUse');
  const show = p => {
    pick = p;
    prev.innerHTML = p.i ? `<img src="${esc(p.i)}" alt="${esc(p.n || '')}">` : '';
    const t = document.createElement('div');
    t.innerHTML = p.err ? `<span style="color:var(--red)">${esc(p.err)}</span>` : `<b>${esc(p.n || '')}</b><br>${esc(p.s)} ${esc(p.cn)}${p.r ? ' &middot; ' + esc(p.r) : ''}`;
    prev.append(t);
    use.disabled = !!p.err || !p.s;
  };
  const altBox = d.querySelector('.alts');
  if (altBox) (orig.alt || []).forEach(([s, cn, th, img, r]) => {
    const x = document.createElement('button'); x.type = 'button';
    x.innerHTML = `${th ? `<img loading="lazy" src="${esc(th)}" alt="">` : ''}<span>${esc(s)} ${esc(cn)}</span>`;
    x.onclick = () => { altBox.querySelectorAll('.sel').forEach(y => y.classList.remove('sel')); x.classList.add('sel'); show({ n: orig.n, s, cn, i: img || th, r }); };
    altBox.append(x);
  });
  const look = async () => {
    const raw = d.querySelector('#pdIn').value.trim();
    if (!raw) return;
    prev.innerHTML = '<span class="pr-sub">Looking up&hellip;</span>';
    const m = raw.match(/^([A-Za-z0-9]{2,6})\s*#?\s*([0-9][\w★\-]*)$/);
    const url = m ? `https://api.scryfall.com/cards/${encodeURIComponent(m[1].toLowerCase())}/${encodeURIComponent(m[2])}`
                  : `https://api.scryfall.com/cards/named?fuzzy=${encodeURIComponent(raw)}`;
    try {
      const r = await fetch(url);
      const j = await r.json();
      if (!r.ok) throw new Error(j.details || 'Not found');
      const imgs = j.image_uris || ((j.card_faces || [])[0] || {}).image_uris || {};
      show({ n: j.name, s: String(j.set).toUpperCase(), cn: j.collector_number, i: imgs.normal || imgs.small || '', r: (j.rarity || '').charAt(0).toUpperCase() });
    } catch (e) {
      if (m) show({ n: '', s: m[1].toUpperCase(), cn: m[2], i: `https://api.scryfall.com/cards/${m[1].toLowerCase()}/${encodeURIComponent(m[2])}?format=image&version=normal`, r: '' });
      else show({ err: 'Couldn’t find that card. Try its set and number instead.' });
    }
  };
  d.querySelector('#pdGo').onclick = look;
  d.querySelector('#pdIn').onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); look(); } };
  use.onclick = () => {
    const foil = d.querySelector('#pdFoil').checked ? 1 : 0;
    set({ n: pick.n || `${pick.s} ${pick.cn}`, s: pick.s, cn: pick.cn, i: pick.i || '', r: pick.r || '', fo: foil });
    d.close();
  };
  d.querySelector('#pdFoil').onchange = e => { if (!pick) { set({ fo: e.target.checked ? 1 : 0 }); } };
  const back = d.querySelector('#pdBack');
  if (back) back.onclick = () => { const s = pendLoad(b); delete s[i]; pendSave(b, s); d.close(); el('nBody').querySelectorAll('.pend').forEach(x => x.remove()); renderPendingTop(); };
  d.querySelector('#pdCancel').onclick = () => d.close();
  d.showModal();
}
function st_has(b, i) { return !!pendLoad(b)[i]; }
function renderPendingTop() {
  const body = el('nBody');
  const hold = document.createElement('div');
  renderPending(hold);
  body.prepend(...hold.childNodes);
}

function pendingSubmit(b, cards) {
  const keep = cards.filter(c => c.q > 0);
  const total = keep.reduce((s, c) => s + c.q, 0);
  const title = `Add to collection: ${b.b}`;
  const mk = short => [
    `Batch: ${b.b}`,
    '',
    `${total} card${total === 1 ? '' : 's'} checked on the website. Saving this issue adds them to Collection.`,
    '',
    ...keep.map(c => `- add: ${c.q} ${short ? '' : c.n + ' '}[${c.s} ${c.cn}]${c.fo ? ' foil' : ''}`),
    ...cards.filter(c => !c.q).map(c => `- skip: ${c.n} [${c.s} ${c.cn}]`),
  ].join('\n');
  let body = mk(false);
  let url = `https://github.com/${REPO}/issues/new?title=${encodeURIComponent(title)}&body=${encodeURIComponent(body)}`;
  if (url.length > 7800) { body = mk(true); url = `https://github.com/${REPO}/issues/new?title=${encodeURIComponent(title)}&body=${encodeURIComponent(body)}`; }
  window.open(url, '_blank');
}

/* ---- suggested swaps (proposals.json): pictures side by side, nothing is applied ---- */
function renderProposals(host) {
  if (!PROPOSALS || !(PROPOSALS.groups || []).length) return;
  const box = document.createElement('div'); box.className = 'prop';
  box.innerHTML = `<h3 class="section-title">${esc(PROPOSALS.title || 'Suggested changes')}</h3><p class="pr-sub">${esc(PROPOSALS.intro || '')}</p>`;
  const fig = (o, label, now) => {
    const f = document.createElement('figure'); f.className = 'prop-opt' + (now ? ' now' : '');
    f.innerHTML = `<span class="lbl">${esc(label)}</span><img loading="lazy" src="${esc(o.i || '')}" alt="">`
      + `<figcaption>${esc(o.s)} #${esc(o.cn)}<br><b>${esc(o.from || '')}</b>${o.p ? ` &middot; $${Number(o.p).toFixed(2)}` : ''}</figcaption>`;
    if (o.i) f.onclick = () => window.open(hiRes(o.i), '_blank');
    return f;
  };
  PROPOSALS.groups.forEach(g => {
    const h = document.createElement('h4'); h.className = 'prop-group'; h.textContent = g.name; box.append(h);
    (g.items || []).forEach(it => {
      const row = document.createElement('div'); row.className = 'prop-row';
      row.innerHTML = `<div class="prop-name"><b>${esc(it.card)}</b><span class="pr-sub">${esc(it.note || '')}</span></div>`;
      const strip = document.createElement('div'); strip.className = 'prop-strip';
      if (it.current) strip.append(fig(it.current, 'Now', true));
      (it.options || []).forEach((o, i) => strip.append(fig(o, 'Option ' + (i + 1))));
      row.append(strip); box.append(row);
    });
  });
  host.append(box);
}

/* ============================== what's new ============================== */
let newsBuilt = false;
async function initNews() {
  newsBuilt = true;
  const body = el('nBody');
  body.innerHTML = '<div class="empty">Loading&hellip;</div>';
  const ch = await loadChanges();
  body.innerHTML = '';
  renderPending(body);
  renderProposals(body);
  if (!ch.entries.length) { if (!PENDING.length) body.innerHTML = '<div class="empty"><b>No changes yet.</b>Each time Claude updates the collection, the change shows up here.</div>'; return; }
  el('nBlurb').textContent = (PENDING.length ? 'New cards waiting for your check are at the top. ' : '') + 'Every change to the collection, newest first. Cards that were added show their picture; tap one for details.';
  const byName = new Map(BCARDS.map(c => [c.n, c]));
  // the exact printing that was added (BCARDS has one entry per card name, showing another printing's art and foil state)
  const pkey = (n, s, cn) => `${n}|${String(s || '').trim().toUpperCase()}|${String(cn || '').trim().replace(/^0+(?=.)/, '').toLowerCase()}`;
  const byPrint = new Map();
  CARDS.forEach(c => [[c.s, c.cn], ...(c.pr || [])].forEach(([s, cn]) => { const k = pkey(c.n, s, cn); if (!byPrint.has(k)) byPrint.set(k, c); }));
  // back-to-back edits to the same deck (or other "Name: ..." changes) on the same day with no
  // card count changes are shown as one entry: the name once, the changes listed under it
  const dayOf = d => new Date(d).toDateString();
  const prefixOf = e => {
    if (e.baseline || (e.added || []).length || (e.removed || []).length) return null;
    const m = String(e.msg || '').match(/^([^:]{2,60}?)\s*:\s*(.+)$/);
    return m ? { head: m[1].trim(), rest: m[2].trim() } : null;
  };
  const groups = [], byHead = new Map();
  ch.entries.forEach(e => {        // newest first: a group sits where its newest change is
    const p = prefixOf(e);
    if (!p) { groups.push({ single: e }); return; }
    const k = p.head.toLowerCase() + '|' + dayOf(e.date);
    if (byHead.has(k)) { byHead.get(k).items.push({ e, rest: p.rest }); return; }
    const gp = { head: p.head, items: [{ e, rest: p.rest }] };
    byHead.set(k, gp); groups.push(gp);
  });
  groups.forEach(gp => {
    if (gp.single || gp.items.length === 1) return;
    const box = document.createElement('div'); box.className = 'n-entry';
    const when = new Date(gp.items[0].e.date).toLocaleDateString(undefined, { weekday: 'short', month: 'short', day: 'numeric', year: 'numeric' });
    box.innerHTML = `<h3>${esc(gp.head)}</h3><div class="pr-sub">${esc(when)} &middot; ${gp.items.length} changes &middot; no quantity changes</div>
      <ul class="n-list">${gp.items.map(x => `<li>${esc(x.rest.charAt(0).toUpperCase() + x.rest.slice(1))}<span class="n-time">${esc(new Date(x.e.date).toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' }))}</span></li>`).join('')}</ul>`;
    gp.box = box;
  });
  groups.forEach(gp => {
    if (gp.box) { body.append(gp.box); return; }
    const e = gp.single || gp.items[0].e;
    const box = document.createElement('div'); box.className = 'n-entry';
    const when = new Date(e.date).toLocaleDateString(undefined, { weekday: 'short', month: 'short', day: 'numeric', year: 'numeric' });
    const nAdd = (e.added || []).reduce((s, a) => s + a[3], 0), nRem = (e.removed || []).reduce((s, a) => s + a[1], 0);
    box.innerHTML = `<h3>${esc(e.msg)}</h3><div class="pr-sub">${esc(when)}${e.baseline ? '' : ` &middot; ${nAdd ? '+' + nAdd + ' card' + (nAdd === 1 ? '' : 's') : ''}${nAdd && nRem ? ', ' : ''}${nRem ? '\u2212' + nRem + ' removed' : ''}${!nAdd && !nRem ? 'no quantity changes' : ''}`}</div>`;
    if ((e.added || []).length) {
      const g = document.createElement('div'); g.className = 'grid small';
      e.added.forEach(([n, set, num, q]) => {
        const c = byPrint.get(pkey(n, set, num)) || byName.get(n) || { n, s: set, cn: num, q, i: '', th: '', t: '', r: '' };
        const fig = cardFigure(Object.assign({}, c, { s: set || c.s, cn: num || c.cn }), { qtyBadge: false, small: true, onClick: () => openDetail(c) });
        const b = document.createElement('span'); b.className = 'n-plus'; b.textContent = '+' + q;
        fig.querySelector('.fwrap').append(b);
        const cap = document.createElement('div'); cap.className = 'reason'; cap.textContent = n;
        fig.append(cap);
        g.append(fig);
      });
      box.append(g);
    }
    if ((e.removed || []).length) {
      const r = document.createElement('div'); r.className = 'n-minus';
      r.textContent = 'Removed: ' + e.removed.map(([n, q]) => (q > 1 ? q + '\u00d7 ' : '') + n).join(', ');
      box.append(r);
    }
    body.append(box);
  });
}

/* ============================== put away ============================== */
// Everything that changed since the last put-away (putaway.py): new cards to file, cards moving between
// decks / the binder / the boxes, and cards leaving. Step 1 gathers what isn't in your hands yet,
// step 2 files everything by where it goes, in the order you walk your storage. Ticks stay on this device.
function initPutaway() {
  const body = el('paBody');
  body.innerHTML = '';
  if (!PUTAWAY) {
    el('paBlurb').textContent = 'Nothing to show yet: the list is made when the site is rebuilt.';
    return;
  }
  const P = PUTAWAY;
  const KEY = 'putaway:' + P.since;
  let done;
  try { done = new Set(JSON.parse(localStorage.getItem(KEY) || '[]')); } catch (e) { done = new Set(); }
  const save = () => { try { localStorage.setItem(KEY, JSON.stringify([...done])); } catch (e) {} };
  const when = new Date(P.since);
  const whenTxt = isNaN(when) ? P.since : when.toLocaleString([], { weekday: 'short', month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' });
  el('paBlurb').innerHTML = `Everything that changed since <b>${esc(whenTxt)}</b>, the last time it was all put away. `
    + `<b>1</b> Pull out the cards that move. <b>2</b> Sort everything into piles on the couch (the coloured label on each card). <b>3</b> Put each pile away in one sweep. `
    + `Tap a card to tick it; ticks are saved on this device. If a pile's count doesn't match the cards in it, something is missing.`;

  // Binder on hold (until the Marvel cards are in): cards for a NEW pocket wait in a "binder later" stack, and
  // cards a new card would push out stay in the binder for now. Copies joining a pocket that's already there go in.
  const HOLD_KEY = 'putawayBinderHold2';
  let hold = false;     // off by default since Dec 26 2026: the Marvel cards are in and every card has its pocket
  try { hold = localStorage.getItem(HOLD_KEY) === 'on'; } catch (e) {}
  const pk = sl => (P.pockets || {})[sl];
  const isNewPocket = x => /^Chocobo Binder/.test(x.to) && x.slot && pk(x.slot) && ['in', 'swap'].includes(pk(x.slot).kind);
  const isPushedOut = x => /^Chocobo Binder/.test(x.from) && x.fslot && pk(x.fslot) && ['out', 'swap'].includes(pk(x.fslot).kind)
                           && !/^Leaves/.test(x.to) && !/^Deck/.test(x.to);
  const HOLD_TO = 'Binder later (on hold)';
  // cards coming out of the binder still come out (they'd come out anyway)
  const all = P.items.map(x => (hold && isNewPocket(x)) ? Object.assign({}, x, { to: HOLD_TO, holdFor: x.to, tk: null }) : x);
  const items = all.filter(x => x.kind !== 'info');
  const info = all.filter(x => x.kind === 'info');
  const holdBox = document.createElement('div'); holdBox.className = 'pa-info';
  const nHold = items.filter(x => x.to === HOLD_TO).reduce((s, x) => s + x.q, 0);
  holdBox.innerHTML = hold
    ? `<b>Chocobo Binder is on hold.</b> ${nHold} card${nHold === 1 ? '' : 's'} that need a new pocket go in a <b>Binder later</b> stack (their pockets stay empty for now). Cards coming out of the binder still come out, and copies joining a pocket that's already there still go in. `
      + `Leave "Everything is put away" until the binder is done too, so the held cards stay on this list. `
    : `<b>Chocobo Binder: everything goes in now.</b> `;
  const hb = document.createElement('button'); hb.type = 'button'; hb.className = 'btn';
  hb.textContent = hold ? 'Do the binder now' : 'Put the binder on hold';
  hb.onclick = () => { try { localStorage.setItem(HOLD_KEY, hold ? 'off' : 'on'); } catch (e) {} initPutaway(); };
  holdBox.append(hb);
  const fromNew = x => x.from === 'new';
  const area = lbl => /^Deck /.test(lbl) ? 'Decks' : /^Binder later/.test(lbl) ? 'Binder later (on hold)' : /^Chocobo Binder/.test(lbl) ? 'Chocobo Binder'
    : /^Box 1/.test(lbl) ? 'Box 1' : /^Box 2/.test(lbl) ? 'Box 2' : /^Commons/.test(lbl) ? 'Commons drawers'
    : /^Precon/.test(lbl) || / precon$/.test(lbl) ? 'Precons' : /^Leaves/.test(lbl) ? 'Leaving the collection' : 'Other';
  const AREA_ORDER = ['Decks', 'Chocobo Binder', 'Binder later (on hold)', 'Box 1', 'Box 2', 'Commons drawers', 'Precons', 'Leaving the collection', 'Other'];
  const slotOf = lbl => { const m = /p\.(\d+) #(\d+)/.exec(lbl || ''); return m ? (+m[1]) * 100 + (+m[2]) : 0; };
  const rankOf = (lbl, k) => [AREA_ORDER.indexOf(area(lbl)), ...(k || [0, 0, 0, slotOf(lbl)])];
  const cmp = (a, b) => { for (let i = 0; i < Math.max(a.length, b.length); i++) { const d = (a[i] || 0) - (b[i] || 0); if (d) return d; } return 0; };
  const sum = arr => arr.reduce((s, x) => s + x.q, 0);

  // ---- counts that have to add up ----
  const gather = items.filter(x => !fromNew(x));
  const inHand = sum(items.filter(fromNew)) + sum(gather);
  const byArea = {};
  items.forEach(x => { const a = area(x.to); byArea[a] = (byArea[a] || 0) + x.q; });
  const pend = items.filter(x => x.pend);
  const tot = document.createElement('div'); tot.className = 'pa-tot';
  tot.innerHTML = `<span>New cards in hand: <b>${sum(items.filter(fromNew))}</b></span>`
    + `<span>+ to pull out (step 1): <b>${sum(gather)}</b></span>`
    + `<span>= <b>${inHand}</b> cards to file</span>`
    + `<span style="flex-basis:100%;height:0"></span>`
    + AREA_ORDER.filter(a => byArea[a]).map(a => `<span>${esc(a)}: <b>${byArea[a]}</b></span>`).join('')
    + (P.precons && P.precons.length ? `<span style="flex-basis:100%">Already together in their deck box: ${P.precons.map(p => `<b>${esc(p.sheet)}</b> (${p.q} cards)`).join(', ')}</span>` : '')
    + (pend.length ? `<span style="flex-basis:100%">Includes <b>${sum(pend)}</b> cards still waiting on What's new for "Add to collection".</span>` : '');
  tot.insertAdjacentHTML('beforeend', `<span style="flex-basis:100%"><a href="#paStep3" class="link-btn">Jump to Step 3: check and put away each pile \u2193</a></span>`);
  body.append(tot, holdBox);

  const prog = document.createElement('div'); prog.className = 'pa-tot';
  body.append(prog);
  const refreshProg = () => {
    if (typeof updatePileNb === 'function') updatePileNb();
    const g = gather.filter(x => done.has(x.id + '|g')).reduce((s, x) => s + x.q, 0);
    const f = items.filter(x => done.has(x.id + '|f')).reduce((s, x) => s + x.q, 0);
    const so = items.filter(x => fromNew(x) && done.has(x.id + '|s')).reduce((s, x) => s + x.q, 0), nn = sum(items.filter(fromNew));
    prog.innerHTML = `<span>1 · Pulled out: <b class="${g === sum(gather) ? 'ok' : ''}">${g} of ${sum(gather)}</b></span>`
      + `<span>2 · Sorted: <b class="${so === nn ? 'ok' : ''}">${so} of ${nn}</b></span>`
      + `<span>3 · Put away: <b class="${f === inHand ? 'ok' : ''}">${f} of ${inHand}</b></span>`;
    document.querySelectorAll('.pa-grp[data-ids]').forEach(h => {
      const ids = h.dataset.ids.split('\n'), suf = h.dataset.suf;
      const all = items.concat(P.refile || []).filter(x => ids.includes(x.id));
      const n = all.reduce((s, x) => s + x.q, 0), d = all.filter(x => done.has(x.id + suf)).reduce((s, x) => s + x.q, 0);
      h.querySelector('.cnt').textContent = d === n ? `${n} \u2713 done` : `${d} of ${n} done`;
      h.classList.toggle('done', d === n);
    });
  };

  // ---- piles: where each card goes, at the level you sort on the couch (one box column, one drawer, one deck) ----
  const pileOf = lbl => {
    const p = String(lbl || '').split(' \u00b7 ');
    if (p[0] === 'Box 1' || p[0] === 'Box 2' || p[0] === 'Commons') return { pile: p.slice(0, 2).join(' \u00b7 '), rest: p.slice(2).join(' \u00b7 ') };
    if (p[0] === 'Precon') return { pile: 'Precons', rest: p.slice(1).join(' \u00b7 ') };
    if (/^Chocobo Binder/.test(lbl)) return { pile: 'Chocobo Binder', rest: String(lbl).replace(/^Chocobo Binder\s*/, '') };
    if (lbl === 'Binder later (on hold)') return { pile: lbl, rest: '' };
    return { pile: String(lbl), rest: '' };
  };
  const PILE_FILL = { Red: '#e08a76', Blue: '#7fb6df', Green: '#86bf96', White: '#f2e3bd', Black: '#a99fb2',
                      'Multi/Hybrid': '#dcc271', Colorless: '#9aa0a8', Lands: '#c8b48a' };
  const pileFill = pile => { if (/on hold/.test(pile)) return '#f0a35e'; const m = Object.keys(PILE_FILL).find(c => pile.includes(c)); return m ? PILE_FILL[m] : (/Binder/.test(pile) ? '#e8c46a' : /^Deck/.test(pile) ? '#c9a2e8' : '#cfd3d8'); };
  const pileRank = x => { const r = rankOf(x.to, x.tk); return [r[0], r[1], r[2]]; };
  const pileShort = pile => pile.replace(/^Commons \u00b7 /, 'Commons \u00b7 ').replace(' drawer', '');

  // the card already in that spot that this one slots next to (top of the card, so its name shows)
  const nbCard = (lbl, c) => `<div class="pa-nbrow"><small>${lbl}</small><div class="pa-nbimg">${c[3] ? `<img loading="lazy" alt="" src="${esc(c[3])}">` : ''}<b>${esc(c[0])}</b></div></div>`;
  const nbHtml = x => {
    const nb = x.nb;
    if (!nb) return '';
    if (nb.same) return `<div class="pa-nb"><div class="pa-same">Goes with your other ${nb.same} cop${nb.same === 1 ? 'y' : 'ies'} of it</div></div>`;
    return `<div class="pa-nb">${nb.after ? nbCard('Goes right behind', nb.after) : '<div class="pa-same">Goes at the very front of this spot</div>'}`
      + `${nb.before ? nbCard('and in front of', nb.before) : '<div class="pa-same">Goes at the very back of this spot</div>'}</div>`;
  };
  // one card to tick, with a big label saying where it goes
  const pileFigs = [];   // cards in steps 1-2: they show where they go in the pile on the couch
  // boxes and drawers are alphabetised Z -> A (front to back), so a pile is too
  const zToA = (a, b) => String(b).localeCompare(String(a));
  const pileOrder = (a, b) => cmp(a.tk || [], b.tk || []) || slotOf(a.to) - slotOf(b.to) || zToA(a.c.n, b.c.n);
  const onPile = x => done.has(x.id + '|g') || done.has(x.id + '|s');
  const pileCard = (lbl, c) => nbCard(lbl, [c.n, c.s, c.cn, c.th || c.i]);
  const updatePileNb = () => pileFigs.forEach(({ x, box }) => {
    const pl = pileOf(x.to).pile;
    const there = items.filter(y => y !== x && onPile(y) && pileOf(y.to).pile === pl);
    const above = there.filter(y => pileOrder(y, x) < 0).sort(pileOrder).pop();
    const below = there.filter(y => pileOrder(y, x) >= 0).sort(pileOrder)[0];
    const head = `<div class="pa-pilehd">In the ${esc(pl)} pile</div>`;
    if (!above && !below) { box.innerHTML = head + `<div class="pa-same">First card on this pile</div>`; return; }
    box.innerHTML = head + (above ? pileCard('Goes under', above.c) : `<div class="pa-same">Goes on the very top</div>`)
      + (below ? pileCard(above ? 'and on top of' : 'on top of', below.c) : `<div class="pa-same">${above ? 'It\u2019s the new bottom card' : ''}</div>`);
  });
  const fig = (x, suf, line, showPile = true, mode = 'box') => {
    const c = Object.assign({}, x.c, { q: x.q });
    const f = cardFigure(c, { qtyBadge: false, onClick: () => {
      done.has(x.id + suf) ? done.delete(x.id + suf) : done.add(x.id + suf);
      f.classList.toggle('pa-done', done.has(x.id + suf));
      save(); refreshProg(); syncPockets();
    } });
    const pl = pileOf(x.to).pile;
    f.querySelector('.fwrap').insertAdjacentHTML('beforeend', `<span class="pa-check">\u2713</span>${x.q > 1 ? `<span class="pa-q">${x.q}\u00d7</span>` : ''}`
      + (showPile ? `<span class="pa-pile" style="background:${pileFill(pl)}">${esc(pileShort(pl))}</span>` : ''));
    const meta = f.querySelector('.meta');
    if (meta) meta.insertAdjacentHTML('beforeend', `<span class="pa-route">${line}</span>` + (mode === 'pile' ? '<div class="pa-nb pa-pilenb"></div>' : nbHtml(x)));
    if (mode === 'pile' && meta) pileFigs.push({ x, box: meta.querySelector('.pa-pilenb') });
    f.classList.toggle('pa-done', done.has(x.id + suf));
    f.dataset.name = String(x.c.n).toLowerCase();
    return f;
  };
  const groupBlock = (title, list, suf, line, opts = {}) => {
    const h = document.createElement(opts.tag || 'h3'); h.className = 'pa-grp' + (opts.cls ? ' ' + opts.cls : '');
    h.dataset.ids = list.map(x => x.id).join('\n'); h.dataset.suf = suf;
    h.innerHTML = `<span>${opts.html || esc(title)}</span><span class="cnt"></span>`;
    const g = document.createElement('div'); g.className = 'grid small';
    // cards from a precon you're taking apart: in the order they sit in the deck, numbered
    const inDeckOrder = list.length && list.every(x => x.ord);
    list.sort(inDeckOrder ? ((a, b) => a.ord - b.ord) : (opts.sort || ((a, b) => String(a.c.n).localeCompare(String(b.c.n)))))
      .forEach(x => g.append(fig(x, suf, (inDeckOrder ? `<span class="pa-ord">${esc(x.ordl || '#' + x.ord)}</span>` : '') + line(x), opts.showPile !== false, opts.mode || 'box')));
    if (inDeckOrder) h.querySelector('span').insertAdjacentHTML('beforeend', ' <small class="pr-sub">\u00b7 in collector-number order, the way the deck comes</small>');
    (opts.into || body).append(h, g);
    return g;
  };
  const phase = (t, sub) => { const h = document.createElement('h2'); h.className = 'pa-phase'; h.innerHTML = `${t}<small>${sub}</small>`; body.append(h); };
  const groupBy = (list, keyFn, rankFn) => {
    const m = new Map();
    list.forEach(x => { const k = keyFn(x); if (!m.has(k)) m.set(k, []); m.get(k).push(x); });
    return [...m.entries()].sort((a, b) => cmp(rankFn(a[1][0]), rankFn(b[1][0])) || a[0].localeCompare(b[0]));
  };
  const cut = (t, n) => t.length > n ? t.slice(0, n - 1).replace(/[\s,:;(]+$/, '') + '\u2026' : t;
  const srcName = x => x.pend ? `${x.src || 'New cards'} (waiting on What\u2019s new)` : cut(x.src || 'New cards', 90);
  const toLine = x => `<span class="pa-to">\u2192 ${esc(x.to)}</span>${x.holdFor ? `<br>Later: ${esc(x.holdFor)}` : ''}${x.note ? '<br>' + esc(x.note) : ''}`;

  // ---- the piles to lay out ----
  const piles = groupBy(items, x => pileOf(x.to).pile, pileRank);
  const lay = document.createElement('div'); lay.className = 'pa-piles';
  lay.innerHTML = `<div class="pa-piles-h">Piles to lay out on the couch (${piles.length})</div>`
    + piles.map(([p, l]) => `<span class="pa-chip" style="border-color:${pileFill(p)}"><i style="background:${pileFill(p)}"></i>${esc(p)} <b>${sum(l)}</b></span>`).join('');
  body.append(lay);

  // ---- step 1: pull out ----
  if (gather.length) {
    phase('Step 1 \u00b7 Pull these out', 'Cards that move from where they are now. Put each one on its pile (the coloured label), in the spot shown under it, then tick it: each pile stays in put-away order, top card first.');
    groupBy(gather, x => x.from, x => rankOf(x.from, x.fk)).forEach(([from, list]) =>
      groupBlock(from, list, '|g', toLine, { mode: 'pile' }));
  }

  // ---- step 2: sort into piles ----
  phase('Step 2 \u00b7 Sort into piles', 'Go through each stack of new cards. The coloured label is the pile; under the card it shows which card in that pile it goes under or on top of. Tick it once it\u2019s on the pile. Can\u2019t find a card? Type its name.');
  const find = document.createElement('input');
  find.type = 'search'; find.className = 'pa-find'; find.placeholder = 'Find a card: type part of its name';
  body.append(find);
  const sortWrap = document.createElement('div'); body.append(sortWrap);
  groupBy(items.filter(fromNew), srcName, x => [x.pend ? 1 : 0]).forEach(([src, list]) =>
    groupBlock(src, list, '|s', toLine, { into: sortWrap, mode: 'pile' }));
  const extra = document.createElement('div'); body.insertBefore(extra, sortWrap);
  find.oninput = () => {
    const q = straight(find.value).trim().toLowerCase();
    sortWrap.querySelectorAll('.card').forEach(f => { f.hidden = !!q && !f.dataset.name.includes(q); });
    let shown = 0;
    sortWrap.querySelectorAll('.pa-grp').forEach(h => {
      const g = h.nextElementSibling;
      const any = [...g.children].some(f => !f.hidden);
      h.hidden = g.hidden = !any;
      if (any) shown++;
    });
    // not on this list (e.g. a card you pulled out to look at): show where it lives anyway
    extra.innerHTML = '';
    if (q.length < 3 || shown) return;
    const hits = CARDS.filter(c => String(c.n).toLowerCase().includes(q) && c.bx).slice(0, 8);
    const h = document.createElement('div'); h.className = 'pa-sub';
    h.textContent = hits.length ? 'Not on this list. Here is where it lives:' : 'No card by that name in your collection.';
    extra.append(h);
    if (!hits.length) return;
    const g = document.createElement('div'); g.className = 'grid small';
    hits.forEach(c => {
      const f = cardFigure(c, { qtyBadge: true, onClick: () => openDetail(c) });
      const spot = binderSpot(c.n);
      const where = spot ? `Chocobo Binder p.${spot.pg} #${spot.pk}` : c.bx.g;
      f.querySelector('.fwrap').insertAdjacentHTML('beforeend', `<span class="pa-pile" style="background:${pileFill(pileOf(where).pile)}">${esc(pileShort(pileOf(where).pile))}</span>`);
      const meta = f.querySelector('.meta');
      // the cards it sits between in that spot (A-Z)
      let nb = '';
      if (!spot) {
        const k = n => String(n).split(' // ')[0].toLowerCase().replace(/[^a-z0-9 ]/g, '');
        const same = [...new Set(CARDS.filter(x => x.bx && x.bx.g === c.bx.g && !(x.dk && x.dk.length) && k(x.n) !== k(c.n)).map(x => x))]
          .sort((a, b) => k(a.n).localeCompare(k(b.n)));
        // front to back: mythics, rares, uncommons, each Z -> A
        const rr = x => ({ M: 0, R: 1, U: 2, C: 3 })[String(x.r || 'R')[0]] ?? 1;
        const before = (a, b) => rr(a) - rr(b) || k(b.n).localeCompare(k(a.n));   // < 0: a sits in front of b
        same.sort(before);
        const prev = same.filter(x => before(x, c) < 0).pop(), next = same.find(x => before(x, c) > 0);
        nb = `<div class="pa-nb">${prev ? nbCard('Goes right behind', [prev.n, prev.s, prev.cn, prev.th || prev.i]) : '<div class="pa-same">Goes at the very front of this spot</div>'}`
          + `${next ? nbCard('and in front of', [next.n, next.s, next.cn, next.th || next.i]) : ''}</div>`;
      }
      if (meta) meta.insertAdjacentHTML('beforeend', `<span class="pa-route"><span class="pa-to">\u2192 ${esc(where)}</span>${c.dk && c.dk.length ? 'In deck: ' + esc(c.dk.join(', ')) : ''}</span>` + nb);
      g.append(f);
    });
    extra.append(g);
  };

  // ---- step 3: put away, pile by pile ----
  const jump3 = document.createElement('a'); jump3.id = 'paStep3';
  body.append(jump3);
  phase('Step 3 \u00b7 Put each pile away', 'One pile at a time. Inside a pile the cards are in the order they sit: front section to back; in a section mythics, then rares, then uncommons, each Z\u2013A. Sweep through once.');
  let pocketSync = () => {};
  const syncPockets = () => pocketSync();
  // which stacks to show: switch off the ones not sorted yet, to check just the piles already made
  const srcKey = x => fromNew(x) ? srcName(x) : (/^Precon/.test(x.from) ? x.from : 'Pulled out of decks & the binder');
  const SRC_KEY = 'putawaySrcOff:' + P.since;
  let off;
  try { off = new Set(JSON.parse(localStorage.getItem(SRC_KEY) || '[]')); } catch (e) { off = new Set(); }
  const srcs = [...new Set(items.map(srcKey))];
  const chips = document.createElement('div'); chips.className = 'pa-piles';
  chips.innerHTML = '<div class="pa-piles-h">Show cards from (tap to switch a stack off, e.g. ones you haven\u2019t sorted yet):</div>';
  body.append(chips);
  const step3 = document.createElement('div'); body.append(step3);
  const blocks = [];
  piles.forEach(([pile, list]) => {
    const blk = document.createElement('div'); step3.append(blk);
    const h = document.createElement('h3'); h.className = 'pa-pile-h';
    h.dataset.ids = list.map(x => x.id).join('\n'); h.dataset.suf = '|f';
    h.innerHTML = `<span><i style="background:${pileFill(pile)}"></i>${esc(pile)} <small class="pr-sub pa-showing"></small></span><span class="cnt"></span>`;
    h.classList.add('pa-grp');
    blk.append(h);
    if (pile === 'Chocobo Binder' && !hold) pocketSync = binderSpreads(blk, P, done, save, refreshProg);
    const subs = groupBy(list, x => pileOf(x.to).rest || '', x => (x.tk || rankOf(x.to)).slice(0, 4).concat([slotOf(x.to)]));
    const parts = [];
    subs.forEach(([rest, sl]) => {
      let sh = null;
      if (subs.length > 1 || rest) {
        sh = document.createElement('div'); sh.className = 'pa-sub'; sh.textContent = rest || 'Main section'; blk.append(sh);
      }
      const g = document.createElement('div'); g.className = 'grid small';
      sl.sort(pileOrder).forEach(x => {
        const f = fig(x, '|f', fromNew(x) ? `new \u00b7 ${esc(cut(srcName(x), 40))}` : `from <b>${esc(x.from)}</b>`, false);
        f.dataset.src = srcKey(x); f.dataset.q = x.q;
        g.append(f);
      });
      blk.append(g);
      parts.push([sh, g]);
    });
    blocks.push({ blk, h, parts, total: sum(list) });
  });
  const applySrc = () => {
    try { localStorage.setItem(SRC_KEY, JSON.stringify([...off])); } catch (e) {}
    chips.querySelectorAll('.pa-chip').forEach(c => c.classList.toggle('off', off.has(c.dataset.src)));
    blocks.forEach(({ blk, h, parts, total }) => {
      let shown = 0;
      parts.forEach(([sh, g]) => {
        let any = 0;
        [...g.children].forEach(f => { const hide = off.has(f.dataset.src); f.hidden = hide; if (!hide) { any++; shown += +f.dataset.q; } });
        g.hidden = !any; if (sh) sh.hidden = !any;
      });
      blk.hidden = !shown;
      h.querySelector('.pa-showing').textContent = off.size ? `\u00b7 showing ${shown} of ${total}` : '';
    });
  };
  srcs.forEach(src => {
    const c = document.createElement('button'); c.type = 'button'; c.className = 'pa-chip'; c.dataset.src = src;
    c.innerHTML = `${esc(cut(src, 60))} <b>${sum(items.filter(x => srcKey(x) === src))}</b>`;
    c.onclick = () => { off.has(src) ? off.delete(src) : off.add(src); applySrc(); };
    chips.append(c);
  });
  applySrc();

  if (info.length) {
    phase('No move needed', 'Shared copies: one card that two built decks use. It stays in one deck box and moves across when you switch decks.');
    info.forEach(x => { const d = document.createElement('div'); d.className = 'pa-info'; d.innerHTML = `<b>${esc(x.c.n)}</b> \u2192 ${esc(x.to)}. ${esc(x.note)}`; body.append(d); });
  }

  // ---- done ----
  const acts = document.createElement('div'); acts.className = 'pa-actions';
  const fin = document.createElement('button'); fin.className = 'btn primary'; fin.type = 'button';
  fin.textContent = 'Everything is put away';
  fin.onclick = () => {
    const f = items.filter(x => done.has(x.id + '|f')).reduce((s, x) => s + x.q, 0);
    if (f < inHand && !confirm(`Only ${f} of ${inHand} cards are ticked as filed. Mark everything as put away anyway?`)) return;
    const body = `since: ${P.headTime}\n\nEverything up to "${P.commits.length ? P.commits[P.commits.length - 1] : P.baseMsg}" is put away.`;
    window.open(`https://github.com/${REPO}/issues/new?title=${encodeURIComponent('Put away: done')}&body=${encodeURIComponent(body)}`, '_blank');
  };
  acts.append(fin);
  const note = document.createElement('p'); note.className = 'pr-sub';
  note.textContent = 'This opens a GitHub issue. Submit it and the list starts again from now, with only newer changes.';
  body.append(acts, note);
  const more = document.createElement('details'); more.className = 'pa-more';
  more.innerHTML = `<summary>Changes this list covers (${P.commits.length})</summary><ul>${P.commits.map(m => `<li>${esc(m)}</li>`).join('')}</ul>`;
  body.append(more);

  // ---- re-filing for the new layout ----
  if (P.refile && P.refile.length) refileSection(body, P, done, save, refreshProg, fig, groupBy, phase, rankOf, cmp, sum);
  refreshProg();
}

// The binder pages that changed, laid out as the binder opens, with the changed pockets outlined
function binderSpreads(body, P, done, save, refreshProg) {
  if (!BINDER || !BINDER.pages) return () => {};
  const changed = Object.keys(P.pockets || {}).map(Number);
  if (!changed.length) return () => {};
  const pages = new Set();
  changed.forEach(sl => { const pg = Math.floor((sl - 1) / 9) + 1; pages.add(pg); if (pg > 1) pages.add(pg % 2 === 0 ? pg + 1 : pg - 1); });
  const h = document.createElement('h3'); h.className = 'pa-grp';
  h.innerHTML = `<span>Chocobo Binder \u00b7 ${changed.length} pocket${changed.length === 1 ? '' : 's'} changed</span><span class="cnt"></span>`;
  const n = document.createElement('p'); n.className = 'pr-sub';
  n.textContent = 'Green outline = a card goes in. Red = it comes out (pull it in step 1). Gold = the count changes or another card takes the pocket. Tap an outlined pocket to tick it.';
  body.append(h, n);
  const byPg = new Map(BINDER.pages.map(p => [p.pg, p]));
  const sorted = [...pages].filter(p => byPg.has(p)).sort((a, b) => a - b);
  const spreads = [];
  sorted.forEach(pg => {
    const key = pg === 1 ? 1 : (pg % 2 === 0 ? pg : pg - 1);
    let sp = spreads.find(s => s.key === key);
    if (!sp) spreads.push(sp = { key, pgs: [] });
    sp.pgs.push(pg);
  });
  const pocketEls = [];
  const label = (ch) => ch.kind === 'in' ? 'IN' : ch.kind === 'out' ? `OUT: ${ch.was ? ch.was.n : ''}`
    : ch.kind === 'qty' ? `${ch.was.q}\u00d7 \u2192 ${ch.now.q}\u00d7` : `IN \u00b7 replaces ${ch.was ? ch.was.n : ''}`;
  spreads.forEach(sp => {
    const s = document.createElement('section'); s.className = 'bk-spread';
    sp.pgs.sort((a, b) => a - b).forEach(pg => {
      const p = byPg.get(pg);
      const wrap = bkPage(p);
      const grid = wrap.querySelector('.bk-grid');
      [...grid.children].forEach((pk, i) => {
        const sl = (pg - 1) * 9 + i + 1, ch = P.pockets[sl];
        if (!ch) { pk.classList.add('pa-dim'); return; }
        let node = pk;
        if (ch.kind === 'out' && ch.was) {      // now a spare pocket: show the card that comes out
          node = document.createElement('div'); node.className = 'bk-pocket';
          const img = new Image(); img.src = ch.was.i || ch.was.th || ''; img.alt = ch.was.n; node.append(img);
          pk.replaceWith(node);
        }
        node.classList.add('pa-ch', ch.kind);
        node.onclick = e => { e.stopPropagation(); const id = 'pocket|' + sl; done.has(id) ? done.delete(id) : done.add(id); save(); sync(); refreshProg(); };
        node.insertAdjacentHTML('beforeend', `<span class="pa-lbl">${esc(label(ch))}</span>`);
        pocketEls.push([sl, node]);
      });
      if (sp.pgs.length === 1 && pg !== 1) { /* single page of a pair */ }
      s.append(wrap);
    });
    if (sp.key === 1) s.prepend(bkBlank('inside front cover'));
    body.append(s);
  });
  const sync = () => {
    pocketEls.forEach(([sl, node]) => node.classList.toggle('pa-done', done.has('pocket|' + sl)));
    const d = changed.filter(sl => done.has('pocket|' + sl)).length;
    h.querySelector('.cnt').textContent = d === changed.length ? `${d} \u2713 done` : `${d} of ${changed.length} done`;
    h.classList.toggle('done', d === changed.length);
  };
  sync();
  return sync;
}

// Cards already filed that move because the layout changed (new MSH section, companion cards with their set)
function refileSection(body, P, done, save, refreshProg, fig, groupBy, phase, rankOf, cmp, sum) {
  const wrap = document.createElement('details'); wrap.className = 'pa-more'; wrap.style.marginTop = '2.5rem';
  wrap.innerHTML = `<summary><b>Re-file for the new layout \u00b7 ${sum(P.refile)} cards</b> (new MSH section; a set's companion and Commander cards file with the set). Do this after the list above.</summary>`;
  body.append(wrap);
  const inner = document.createElement('div'); wrap.append(inner);
  const h2 = (t, sub) => { const h = document.createElement('h2'); h.className = 'pa-phase'; h.innerHTML = `${t}<small>${sub}</small>`; inner.append(h); };
  const block = (title, list, suf, line) => {
    const h = document.createElement('h3'); h.className = 'pa-grp';
    h.dataset.ids = list.map(x => x.id).join('\n'); h.dataset.suf = suf;
    h.innerHTML = `<span>${esc(title)}</span><span class="cnt"></span>`;
    const g = document.createElement('div'); g.className = 'grid small';
    list.sort((a, b) => String(a.c.n).localeCompare(String(b.c.n))).forEach(x => g.append(fig(x, suf, line(x))));
    inner.append(h, g);
  };
  h2('Pull out', 'Where these cards sit now.');
  groupBy(P.refile, x => x.from, x => x.fk || [9]).forEach(([from, list]) => block(from, list, '|rg', x => `\u2192 <b>${esc(x.to)}</b>`));
  h2('File', 'Their new spot.');
  groupBy(P.refile, x => x.to, x => x.tk || [9]).forEach(([to, list]) => block(to, list, '|rf', x => `from <b>${esc(x.from)}</b>`));
  const b = document.createElement('button'); b.className = 'btn'; b.type = 'button'; b.textContent = 'Re-filing is done';
  b.onclick = () => window.open(`https://github.com/${REPO}/issues/new?title=${encodeURIComponent('Put away: re-file done')}&body=${encodeURIComponent('The cards are in their new sections.')}`, '_blank');
  const a = document.createElement('div'); a.className = 'pa-actions'; a.append(b); inner.append(a);
}

/* ============================== chocobo binder ============================== */
let binderBuilt = false;
const BK_FILL = { White:'#f2e3bd', Blue:'#7fb6df', Black:'#a99fb2', Red:'#e08a76', Green:'#86bf96',
                  Multicolor:'#dcc271', 'Multicolor Hybrid':'#dcc271', Lands:'#c8b48a', Colorless:'#9aa0a8' };

function bkPocket(idx) {
  const d = document.createElement('div');
  if (idx < 0) { d.className = 'bk-pocket spare'; d.textContent = 'spare'; return d; }
  const c = BINDER.cards[idx];
  d.className = 'bk-pocket' + (c.r === 'Mythic' ? ' mythic' : '') + (c.fo ? ' foil' : '');
  d.title = c.n;
  d.onclick = () => { hideHover(); openDetail(c); };
  if (canHover && c.i) { d.onmouseenter = e => showHover(c, e); d.onmousemove = moveHover; d.onmouseleave = hideHover; }
  const fallback = () => {
    const f = document.createElement('div');
    f.className = 'bk-fb'; f.style.background = BK_FILL[c.c] || '#ccc';
    f.innerHTML = `<span><b>${esc(c.n)}</b></span><small>${esc(c.s)} ${esc(c.cn)} &middot; ${esc(c.r)}</small>`;
    d.prepend(f);
    return f;
  };
  if (c.i) {
    const img = new Image();
    img.loading = 'lazy'; img.alt = c.n; img.src = c.i;
    // a picture that fails to load (Scryfall busy, connection blip): show the plain card, then try again a few times
    img.onerror = () => {
      img.remove();
      const f = fallback();
      const again = n => setTimeout(() => {
        const t = new Image();
        t.alt = c.n;
        t.onload = () => f.replaceWith(t);
        t.onerror = () => { if (n < 4) again(n + 1); };
        t.src = c.i + (c.i.includes('?') ? '&' : '?') + 'retry=' + n;
      }, 2000 * n + Math.random() * 1500);
      again(1);
    };
    d.append(img);
  } else fallback();
  if (c.q > 1) { const q = document.createElement('span'); q.className = 'bk-qty'; q.textContent = c.q + 'x'; d.append(q); }
  if (c.fo) { const f = document.createElement('span'); f.className = 'bk-foil'; f.textContent = (c.q > 1 && c.fo < c.q) ? c.fo + ' FOIL' : 'FOIL'; d.append(f); }
  if (c.p) { const t = document.createElement('span'); t.className = 'bk-price'; t.textContent = '$' + c.p.toFixed(2); d.append(t); }
  if (c.dk && c.dk.length) {
    const t = document.createElement('div'); t.className = 'bk-decks' + (c.sh ? ' shared' : '');
    // a sideboard copy ("Side: Arahbo") reads SIDE over the deck name, like IN DECK does
    const allSide = c.dk.every(x => /^Side: /.test(x));
    const names = allSide ? c.dk.map(x => x.replace(/^Side: /, '')) : c.dk;
    const head = allSide ? 'Side' : (c.sh ? `Shared \u00b7 ${c.q === 1 ? '1 copy' : c.q + ' copies'}` : (c.dk.length > 1 ? 'In decks \u00b7 copy each' : 'In deck'));
    t.innerHTML = `<small>${head}</small>${names.map(esc).join(c.sh ? ' + ' : '<br>')}` + (c.st ? `<small class="bk-stay">${c.st} still in this pocket</small>` : '');
    d.title = c.sh ? `${c.n} \u2014 ${c.q === 1 ? 'one copy' : c.q + ' copies'} shared by ${c.dk.join(' and ')}`
                   : `${c.n} \u2014 in ${c.dk.join(', ')}${c.dk.length > 1 ? ' (a copy in each)' : ''}`;
    d.append(t);
  }
  return d;
}

function bkPage(p) {
  const wrap = document.createElement('div');
  wrap.className = 'bk-page';
  const desc = p.l.length <= 5 ? p.l.join(' · ') : p.l[0] + ' … ' + p.l[p.l.length - 1];
  wrap.innerHTML = `<div class="bk-ph"><b>Page ${p.pg}</b><span>${esc(desc || 'spare pockets')}</span></div>`;
  const g = document.createElement('div');
  g.className = 'bk-grid';
  p.s.forEach(i => g.append(bkPocket(i)));
  wrap.append(g);
  return wrap;
}

function bkBlank(text) {
  const b = document.createElement('div');
  b.className = 'bk-blank'; b.textContent = text;
  return b;
}

function initBinder() {
  binderBuilt = true;
  const body = el('bkBody');
  if (!BINDER || !BINDER.pages || !BINDER.pages.length) {
    el('bkBlurb').textContent = '';
    body.innerHTML = '<div class="empty"><b>No "Chocobo Binder" tab found in the workbook.</b>Add one, then rebuild the catalog.</div>';
    el('bkJump').hidden = true;
    return;
  }
  const pages = BINDER.pages;
  const spare = pages.reduce((n, p) => n + p.s.filter(i => i < 0).length, 0);
  const filled = pages.length * 9 - spare;
  const copies = pages.reduce((n, p) => n + p.s.reduce((m, i) => m + (i >= 0 ? BINDER.cards[i].q : 0), 0), 0);
  el('bkBlurb').innerHTML = `<b>${filled}</b> pockets filled holding <b>${copies}</b> cards &middot; <b>${spare}</b> spare pockets &middot; ${pages.length} pages &middot; about <b>$${Math.round(BINDER.value).toLocaleString()}</b>. Copies of a card share one pocket, marked 3x, 2x and so on at the top right. Laid out the way the binder opens: page 1 on its own, then two pages at a time. Orange outline = mythic. Rainbow shine = foil. A gold band across a card names the built deck (Jodah, Najeela) it's pulled into; an orange band marked Shared means you own one copy and both decks use it, while a gold band listing both decks means each deck has its own copy. Click a card for details.`;

  const spreads = [[pages[0]]];
  for (let i = 1; i < pages.length; i += 2) spreads.push(pages.slice(i, i + 2));
  spreads.forEach((sp, k) => {
    const s = document.createElement('section');
    s.className = 'bk-spread'; s.id = 'bk-' + sp[0].pg;
    if (sp.length === 1 && k === 0) s.append(bkBlank('inside front cover'));
    sp.forEach(p => s.append(bkPage(p)));
    if (sp.length === 1 && k > 0) s.append(bkBlank('inside back cover'));
    body.append(s);
  });

  const jump = el('bkJump'), seen = new Set();
  pages.forEach(p => p.l.forEach(l => {
    if (seen.has(l)) return;
    seen.add(l);
    const o = document.createElement('option');
    o.value = 'bk-' + (p.pg === 1 ? 1 : (p.pg % 2 === 0 ? p.pg : p.pg - 1));
    o.textContent = `${l} · p${p.pg}`;
    jump.append(o);
  }));
  jump.onchange = () => {
    const t = jump.value && document.getElementById(jump.value);
    if (t) t.scrollIntoView({ behavior: 'smooth', block: 'start' });
    jump.value = '';
  };
  el('bkPrice').onchange = e => document.body.classList.toggle('bk-hide-price', !e.target.checked);
  el('bkDecks').onchange = e => document.body.classList.toggle('bk-hide-decks', !e.target.checked);
}
</script>
</body>
</html>
"""


# ----------------------------------------------------------------------------
# Price history: one snapshot a day of every printing you own (for the Prices tab)
# ----------------------------------------------------------------------------

HISTORY_DAYS = 400   # older snapshots are dropped


def update_price_history(path, records, collection, by_key, wants=()):
    """prices_history.json = {"dates": [...], "keys": ["SET NUM", ...], "p": [[cents, ...] per date]}.
    Foil printings (Notes 'Foil: SET NUM') are tracked at the foil price. Today's snapshot
    replaces any earlier one from the same day (UTC)."""
    foils = foil_printings(collection)
    hist = {"dates": [], "keys": [], "p": []}
    if os.path.exists(path):
        try:
            with open(path, encoding="utf-8") as fh:
                old = json.load(fh)
            if isinstance(old.get("dates"), list) and isinstance(old.get("keys"), list):
                hist = {"dates": old["dates"], "keys": old["keys"], "p": old.get("p") or []}
        except (OSError, ValueError):
            pass
    pos = {k: i for i, k in enumerate(hist["keys"])}

    today = {}
    for r in records:
        s_, n_ = str(r.get("s") or "").upper(), str(r.get("cn") or "").split(",")[0].strip()
        if not s_ or not n_:
            continue
        key = f"{s_} {n_}"
        card = by_key.get((s_, n_)) or by_key.get((s_, normalise_num(n_))) or {}
        foil = (s_, normalise_num(n_)) in foils
        usd = card.get("usd_foil") if foil else card.get("usd")
        usd = usd or card.get("usd") or card.get("usd_foil")
        try:
            today[key] = int(round(float(usd) * 100))
        except (TypeError, ValueError):
            continue
    for w in wants:                      # want-list printings, at the price the want asks for
        if w.get("key") and w.get("p") is not None:
            k = w["key"] + (" foil" if w.get("fo") else "")
            today[k] = int(round(w["p"] * 100))
    for key in sorted(today):
        if key not in pos:
            pos[key] = len(hist["keys"])
            hist["keys"].append(key)
    row = [None] * len(hist["keys"])
    for key, cents in today.items():
        row[pos[key]] = cents
    while row and row[-1] is None:
        row.pop()

    date = datetime.now(timezone.utc).strftime("%Y-%m-%d")
    if hist["dates"] and hist["dates"][-1] == date:
        hist["p"][-1] = row
    else:
        hist["dates"].append(date)
        hist["p"].append(row)
    if len(hist["dates"]) > HISTORY_DAYS:
        cut = len(hist["dates"]) - HISTORY_DAYS
        hist["dates"], hist["p"] = hist["dates"][cut:], hist["p"][cut:]
    data = json.dumps(hist, separators=(",", ":")).encode("utf-8")
    _atomic_write(path, data)
    print(f"  price history: {len(hist['dates'])} day(s), {len(today):,} printings priced today")


# ----------------------------------------------------------------------------
# Phone app files (written next to the catalog page)
# ----------------------------------------------------------------------------

SITE_URL = "https://alexanduur.github.io/mtg-collection/"

APP_FILES = ("manifest.webmanifest", "sw.js", "icon-192.png", "icon-512.png")

MANIFEST = {
    "name": "MTG Card Catalog",
    "short_name": "MTG Catalog",
    "start_url": "./",
    "scope": "./",
    "display": "standalone",
    "background_color": "#101418",
    "theme_color": "#101418",
    "icons": [
        {"src": "icon-192.png", "sizes": "192x192", "type": "image/png", "purpose": "any maskable"},
        {"src": "icon-512.png", "sizes": "512x512", "type": "image/png", "purpose": "any maskable"},
    ],
}

# Offline support. The page itself: newest copy when online, the last copy when offline.
# Card pictures from Scryfall: kept after you've seen them (up to IMG_MAX), so they show offline too.
SERVICE_WORKER = r"""
const VERSION = '__VERSION__';
const PAGE_CACHE = 'mtg-page-' + VERSION;
const IMG_CACHE = 'mtg-img-v1';
const IMG_MAX = 1500;
const SHELL = ['./', 'index.html', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(PAGE_CACHE).then(c => c.addAll(SHELL).catch(() => {})).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(
    keys.filter(k => k.startsWith('mtg-page-') && k !== PAGE_CACHE).map(k => caches.delete(k))
  )).then(() => self.clients.claim()));
});

async function trimImages() {
  const c = await caches.open(IMG_CACHE);
  const keys = await c.keys();
  for (let i = 0; i < keys.length - IMG_MAX; i++) await c.delete(keys[i]);
}

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  if (url.hostname === 'cards.scryfall.io') {
    e.respondWith((async () => {
      const c = await caches.open(IMG_CACHE);
      const hit = await c.match(req.url);
      if (hit) return hit;
      try {
        const res = await fetch(req.url, { mode: 'cors' });
        if (res.ok) { c.put(req.url, res.clone()).then(trimImages); return res; }
      } catch (err) { /* no CORS or offline: plain request below */ }
      return fetch(req);
    })());
    return;
  }

  if (url.origin === location.origin) {
    e.respondWith((async () => {
      const c = await caches.open(PAGE_CACHE);
      try {
        const res = await fetch(req, { cache: 'no-cache' });
        if (res.ok) c.put(req, res.clone());
        return res;
      } catch (err) {
        return (await c.match(req, { ignoreSearch: true })) ||
               (req.mode === 'navigate' ? await c.match('./') || await c.match('index.html') : undefined) ||
               Response.error();
      }
    })());
  }
});
"""


def _png(size, pixel):
    """Tiny PNG writer (standard library only). pixel(x, y) -> (r, g, b)."""
    import struct
    import zlib
    raw = bytearray()
    for y in range(size):
        raw.append(0)
        for x in range(size):
            raw.extend(pixel(x, y))
    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", size, size, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(bytes(raw), 9)) + chunk(b"IEND", b""))


def app_icon(size):
    """Dark square with a gold-edged card and five mana-colour dots - the home-screen icon."""
    bg, gold, face = (16, 20, 24), (220, 194, 113), (23, 29, 36)
    dots = [(242, 227, 189), (127, 182, 223), (169, 159, 178), (224, 138, 118), (134, 191, 150)]
    w, h = 0.44 * size, 0.60 * size            # card, kept inside the maskable safe zone
    x0, y0 = (size - w) / 2, (size - h) / 2
    r, edge = 0.05 * size, max(2.0, 0.022 * size)
    dot_r, dot_y = 0.034 * size, y0 + h * 0.70
    dot_x = [size / 2 + (k - 2) * 0.078 * size for k in range(5)]

    def inside(x, y, inset):
        ax, ay, bx, by, rr = x0 + inset, y0 + inset, x0 + w - inset, y0 + h - inset, max(0.0, r - inset)
        if x < ax or x > bx or y < ay or y > by:
            return False
        cx = min(max(x, ax + rr), bx - rr)
        cy = min(max(y, ay + rr), by - rr)
        return (x - cx) ** 2 + (y - cy) ** 2 <= rr * rr

    def pixel(px, py):
        x, y = px + 0.5, py + 0.5
        for k, cx in enumerate(dot_x):
            if (x - cx) ** 2 + (y - dot_y) ** 2 <= dot_r * dot_r:
                return dots[k]
        if inside(x, y, edge):
            # a gold diamond in the top half of the card
            if abs(x - size / 2) / (0.09 * size) + abs(y - (y0 + h * 0.36)) / (0.13 * size) <= 1:
                return gold
            return face
        if inside(x, y, 0):
            return gold
        return bg
    return _png(size, pixel)


def write_app_files(out_dir, version):
    """manifest.webmanifest, sw.js and the two icons, next to the catalog page.
    Icons are only drawn once; the others are rewritten when they change."""
    files = {
        "manifest.webmanifest": json.dumps(MANIFEST, indent=2).encode("utf-8"),
        "sw.js": SERVICE_WORKER.replace("__VERSION__", version).encode("utf-8"),
    }
    for name, data in files.items():
        path = os.path.join(out_dir, name)
        if os.path.exists(path):
            with open(path, "rb") as fh:
                if fh.read() == data:
                    continue
        _atomic_write(path, data)
    for size in (192, 512):
        path = os.path.join(out_dir, f"icon-{size}.png")
        if not os.path.exists(path):
            _atomic_write(path, app_icon(size))


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--xlsx", default="mtg_collection.xlsx")
    ap.add_argument("--sheet", default="Collection")
    ap.add_argument("--out", default="mtg_catalog.html")
    ap.add_argument("--cache-dir", default=None, help="where to keep the Scryfall download")
    ap.add_argument("--refresh", action="store_true", help="download fresh card data even if the cache looks current")
    ap.add_argument("--offline", action="store_true", help="use the cached card data, never download")
    ap.add_argument("--ref-dir", default=None,
                    help="where to write the lookup CSV and the two JSON files (default: next to the workbook)")
    ap.add_argument("--no-ref", action="store_true", help="don't write the reference files")
    ap.add_argument("--price-history", default=None,
                    help="add today's prices to this JSON file (the website's Prices tab reads it)")
    ap.add_argument("--site-url", default=SITE_URL,
                    help="the website address, used for Share links made from the copy on this PC")
    args = ap.parse_args()

    if not os.path.exists(args.xlsx):
        sys.exit(f"Can't find {args.xlsx}. Point at it with --xlsx.")

    xlsx_dir = os.path.dirname(os.path.abspath(args.xlsx))
    cache_dir = args.cache_dir or xlsx_dir
    os.makedirs(cache_dir, exist_ok=True)
    ref_dir = args.ref_dir or xlsx_dir
    if not args.no_ref:
        os.makedirs(ref_dir, exist_ok=True)

    print("Card data")
    cache = ensure_cache(cache_dir, refresh=args.refresh, offline=args.offline)
    published = read_stamp(os.path.join(cache_dir, STAMP_NAME))

    wb = openpyxl.load_workbook(args.xlsx, data_only=True)
    collection = load_collection(wb, args.sheet)

    ref = None
    if not args.no_ref:
        ref_stamp_path = os.path.join(cache_dir, REF_STAMP)
        json_current = (
            published
            and read_stamp(ref_stamp_path) == f"{published}|{os.path.abspath(ref_dir)}"
            and all(os.path.exists(os.path.join(ref_dir, n)) for n in (ORACLE_JSON, PRICES_JSON))
        )
        ref = ReferenceBuilder(owned_by_printing(collection), want_json=not json_current or args.refresh)

    by_key, by_name, by_name_all = build_index(cache, ref)
    # box sections in the order they sit in the box: newest set at the front, Other at the back
    sec_rel = {}
    for c in by_key.values():
        st = str(c.get("set") or "").upper()
        if st in PHYS_SECTIONS and c.get("rel"):
            # the set's own release date: the date most of its cards carry (late bonus printings come later)
            sec_rel.setdefault(st, {})
            sec_rel[st][c["rel"]] = sec_rel[st].get(c["rel"], 0) + 1
    sec_rel = {k: max(v.items(), key=lambda kv: kv[1])[0] for k, v in sec_rel.items()}
    section_order = sorted(PHYS_SECTIONS, key=lambda x: sec_rel.get(x, ""), reverse=True)

    if ref is not None:
        print("Reference files")
        ref.write_csv(os.path.join(ref_dir, LOOKUP_CSV))
        if ref.want_json:
            ref.write_json(ref_dir, published[:10] if published else "unknown")
            if published:
                with open(ref_stamp_path, "w", encoding="utf-8") as fh:
                    fh.write(f"{published}|{os.path.abspath(ref_dir)}")
        else:
            print(f"  {ORACLE_JSON} and {PRICES_JSON} already match "
                  f"Scryfall's {published[:10]} data")
        ref = None   # free the memory before building the page
        write_card_images(os.path.join(ref_dir, IMAGES_JSON), collection, by_key)

    print("Workbook")
    records, unmatched = build_collection_records(collection, by_key, by_name, by_name_all, section_order)

    decks = parse_decks(wb)
    decks = enrich_decks(decks, by_key, by_name, by_name_all)
    deck_updates(decks, args.xlsx)
    print(f"  found {len(decks)} deck(s): " + ", ".join(f'{d["sheet"]}\u2192{d["name"]}' for d in decks[:6]) +
          (" ..." if len(decks) > 6 else ""))

    binder = load_binder(wb, by_key, by_name, by_name_all, decks, collection)
    try:
        putaway = build_putaway(sys.modules[__name__], args.xlsx, wb, decks, by_key, by_name, by_name_all, section_order)
    except Exception as exc:          # the rest of the site still builds
        import traceback
        traceback.print_exc()
        print(f"  put away: skipped ({exc})")
        putaway = None

    asof = datetime.now(timezone.utc).strftime("%d %B %Y").lstrip("0")
    site_url = args.site_url if args.site_url.endswith("/") else args.site_url + "/"
    html = PAGE.replace("__SITE_URL__", json.dumps(site_url), 1)
    html = html.replace("__DATA__", json.dumps(records, separators=(",", ":")))
    html = html.replace("__DECKS__", json.dumps(decks, separators=(",", ":")))
    html = html.replace("__ASOF__", asof)
    html = html.replace("__BINDER__", json.dumps(binder, separators=(",", ":")))
    html = html.replace("__SECTION_ORDER__", json.dumps(section_order), 1)
    try:
        with open(os.path.join(os.path.dirname(os.path.abspath(args.xlsx)), "putaway_state.json"), encoding="utf-8") as fh:
            display = json.load(fh).get("display") or []
    except (OSError, ValueError):
        display = []
    html = html.replace("__DISPLAY__", json.dumps(display), 1)
    html = html.replace("__PUTAWAY__", json.dumps(putaway, separators=(",", ":")), 1)
    html = html.replace("__BASICS__", json.dumps(basic_land_art(by_name_all), separators=(",", ":")))
    wants = load_wants(wb, by_key, by_name, by_name_all, collection)
    html = html.replace("__WANTS__", json.dumps(wants, separators=(",", ":")), 1)
    pending = load_pending(wb, by_key, by_name, by_name_all)
    proposals = load_proposals(args.xlsx, by_key, by_name, by_name_all)
    html = html.replace("__PENDING__", json.dumps(pending, separators=(",", ":")), 1)
    html = html.replace("__PROPOSALS__", json.dumps(proposals, separators=(",", ":")), 1)
    html = html.replace("__BG__", background_layer(), 1)
    with open(args.out, "w", encoding="utf-8") as fh:
        fh.write(html)
    if args.price_history:
        update_price_history(args.price_history, records, collection, by_key, wants)
        # for the want-list alerts (see want_alerts.py)
        _atomic_write(os.path.join(os.path.dirname(os.path.abspath(args.price_history)), "wants.json"),
                      json.dumps([{k: w.get(k) for k in ("n", "s", "cn", "p", "tg", "fo", "key")} for w in wants],
                                 separators=(",", ":")).encode("utf-8"))
    write_card_index(os.path.join(os.path.dirname(os.path.abspath(args.out)), CARD_INDEX), by_name)
    write_app_files(os.path.dirname(os.path.abspath(args.out)),
                    datetime.now(timezone.utc).strftime("%Y%m%d%H%M%S"))

    copies = sum(r["q"] for r in records)
    worth = sum((r["p"] or 0) * r["q"] for r in records)
    no_img = sum(1 for r in records if not r["th"])

    print(f"\nWrote {args.out}")
    print(f"  {len(records):,} rows, {copies:,} copies, about ${worth:,.0f} at lowest listed price")
    if no_img:
        print(f"  {no_img} rows have no image")
    if unmatched:
        print(f"  {len(unmatched)} rows matched no printing, for example: {', '.join(unmatched[:5])}")


if __name__ == "__main__":
    main()
