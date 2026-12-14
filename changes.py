#!/usr/bin/env python3
"""
Writes changes.json for the website's "What's new" tab: one entry per commit that
changed mtg_collection.xlsx, with the cards whose copies went up or down.

Compares the Collection sheet commit by commit (by card name, so a row that is only
split or merged between printings doesn't show as added and removed). The first
commit in the history is the starting point, listed without a card diff.

Usage (inside a full git checkout):  python changes.py OUT.json [--max 150]
"""

import io
import json
import subprocess
import sys

import openpyxl

XLSX = "mtg_collection.xlsx"


def git(*args):
    return subprocess.run(["git", *args], check=True, capture_output=True).stdout


def collection_at(sha):
    """{card name: (total copies, {(set, num): copies})} from the Collection sheet at a commit."""
    wb = openpyxl.load_workbook(io.BytesIO(git("show", f"{sha}:{XLSX}")), read_only=True, data_only=True)
    ws = wb["Collection"]
    rows = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else "" for h in next(rows)]
    ix = {h: i for i, h in enumerate(header)}
    out = {}
    for r in rows:
        name = r[ix["Card"]] if "Card" in ix else None
        if not name:
            continue
        name = str(name).strip()
        try:
            q = int(r[ix["Qty"]])
        except (TypeError, ValueError, KeyError):
            q = 1
        set_ = str(r[ix["Set"]] or "").split(",")[0].strip() if "Set" in ix else ""
        num = str(r[ix["Collector #"]] or "").split(",")[0].strip() if "Collector #" in ix else ""
        tot, prints = out.get(name, (0, {}))
        prints[(set_, num)] = prints.get((set_, num), 0) + q
        out[name] = (tot + q, prints)
    wb.close()
    return out


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    out_path = sys.argv[1]
    limit = int(sys.argv[sys.argv.index("--max") + 1]) if "--max" in sys.argv else 150

    log = git("log", "--reverse", "--format=%H%x09%aI%x09%s", "--", XLSX).decode("utf-8").strip().splitlines()
    commits = [line.split("\t", 2) for line in log if line.strip()]
    commits = commits[-(limit + 1):]

    entries, prev = [], None
    for i, (sha, date, msg) in enumerate(commits):
        try:
            cur = collection_at(sha)
        except Exception as exc:          # a commit whose workbook can't be read: skip it
            print(f"  skipped {sha[:7]}: {exc}")
            continue
        if prev is None:
            entries.append({"date": date, "msg": msg, "baseline": True})
        else:
            added, removed = [], []
            for name in sorted(set(cur) | set(prev)):
                now, before = cur.get(name, (0, {})), prev.get(name, (0, {}))
                d = now[0] - before[0]
                if d > 0:
                    # the printing whose copies went up (else the first printing listed)
                    grown = [k for k, q in now[1].items() if q > before[1].get(k, 0)] or list(now[1])
                    set_, num = grown[0]
                    added.append([name, set_, num, d])
                elif d < 0:
                    removed.append([name, -d])
            entries.append({"date": date, "msg": msg, "added": added, "removed": removed})
        prev = cur

    entries.reverse()
    with open(out_path, "w", encoding="utf-8") as fh:
        json.dump({"entries": entries}, fh, separators=(",", ":"))
    print(f"  changes.json: {len(entries)} entr{'y' if len(entries) == 1 else 'ies'}")


if __name__ == "__main__":
    main()
