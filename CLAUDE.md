# Working on this repo

This repository is the master copy of the MTG collection and the source of the website
https://alexanduur.github.io/mtg-collection/ . The repo is PUBLIC.

## Making collection changes
1. Always start from the latest `main`: clone or `git pull` before touching `mtg_collection.xlsx`.
   Never rebuild the workbook from an older copy (a Project file, an upload, a Drive copy) -
   that is how added cards used to get lost.
2. Edit `mtg_collection.xlsx` with openpyxl, keeping every sheet and the existing conventions
   (Collection columns: Color, Mana, Rarity, Card, Set, Qty, Legality, Notes, Collector #, Type;
   Summary formulas extended to the last row; Chocobo Binder layout).
3. Commit with a message that says what changed (e.g. "Add 3 cards from the Wild Things order")
   and push to `main`. The "Build catalog" workflow rebuilds and publishes the site in a few minutes.
4. Tell the owner what changed, the same way as before (lists, binder moves by page and slot).

## Public repo: check before every push
Everything pushed here is public and stays in the history. Before pushing, look for anything
that shouldn't be public - full names of other people, contact details, addresses, what was paid
to someone, private notes - and ask the owner before pushing it.

## Reference data
Scryfall can't be reached from a Claude session. The workflow publishes the reference files
on the `data` branch (gzip): `mtg_lookup_1.csv.gz`, `scryfall_prices.json.gz`,
`scryfall_oracle_trimmed.json.gz`, `card_images.json.gz`, plus `prices_history.json`.
Get them with: `git fetch --depth 1 origin data && git archive origin/data | tar -x -C /tmp/ref`
