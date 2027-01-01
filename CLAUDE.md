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

## New cards: more than 10 go to Pending first
When the owner sends more than 10 new cards at once, don't write them into Collection. Put them on
the "Pending" sheet (Batch | Color | Mana | Rarity | Card | Set | Qty | Legality | Notes | Collector # |
Type | Added), all rows of one delivery under the same Batch name (e.g. "50-cent singles (Dec 15)"),
using the same Color / Mana / Rarity / Legality / Type conventions as Collection. Put anything he
should look at in Notes (e.g. "You wrote 151 - only printing is AVR 141"; "Foil" for foils).
Commit and push; the What's new tab then shows the batch at the top, grouped by colour and ordered
Mythic -> Common, Z -> A (he can flip to A -> Z), with each card's picture so he can check it against
the card in hand. He fixes counts (- / +) or picks the right printing / card ("Wrong card"), then
"Add to collection" opens an issue "Add to collection: <batch>"; the "Add pending cards from issue"
workflow (add_pending.py) adds the cards to Collection (one row per printing, adding to an existing
printing's count, "Other printing owned" / "Foil: SET NUM" notes), removes the batch from Pending,
stretches the Summary formulas and rebuilds. 10 cards or fewer still go straight into Collection.
Exception (owner, Dec 23 2026): a sealed precon's list is fixed, so it skips Pending. Match it to the official
decklist, make its deck tab, and add it straight into Collection (basics only in the deck tab; run add_pending.py
with a "- add: QTY Name [SET NUM] foil" list to get the usual notes, Summary and Want List handling). Still tell
him about anything uncertain, e.g. a printing he may already have on file from the same box.

## Want List
The "Want List" sheet (Card | Set | Collector # | Foil | Target price | Notes | Added) feeds the
website's Want list tab. Set / number are optional (blank = cheapest paper printing is tracked,
skipping gold-bordered, oversized and collector-only printings - owner, Dec 31 2026). Wanted cards he already owns in another
version get a "Pretty version" tag automatically (from Collection);
Foil = "Y" to track the foil price; Added = the date it went on the list. A card can have several
rows, one per printing the owner would buy, each with its own target. When a card's price
reaches its target, the daily build opens a GitHub issue ("Price alert: ...") so the owner gets
a notification. When the owner gets a wanted card, it comes off the list only if the artwork matches:
a row is removed when a printing with the same Scryfall illustration_id ("art" in
scryfall_oracle_trimmed.json) is added - e.g. J22 208 Leonin Warleader clears PM19 23p (same art) but
keeps SLD 22; J25 58 Brimaz clears J25 58 but keeps SLD 497. A row with no set/number is cleared by any
copy. add_pending.py does this automatically; after adding cards straight into Collection, run
`python want_cleanup.py /tmp/ref/scryfall_oracle_trimmed.json SET NUM [SET NUM ...]` and tell him what came off.
The website's "Do I own this?" checker can add cards too: it opens an issue titled "Want list: add ..."
and the "Want list from issue" workflow (add_wants.py) adds the lines, rebuilds and closes it. Only
issues opened by the repo owner are acted on. Pull before editing - the list may have changed.

## Deck edits from the website
In My decks, flat-list deck tabs (Qty | Card | ... | Deck Info) can be edited: Replace / Remove /
Add a card, choosing which owned printing goes in. Save opens an issue "Deck edit: <sheet>" and the
"Deck edit from issue" workflow (edit_deck.py) rewrites columns A-J of that sheet (the Deck Info
panel in K-L stays put), rebuilds and closes it. Only the repo owner's issues are acted on.
A deck edit can also set the companion ("- companion: Name [SET NUM]"): edit_deck.py writes the
Deck Info "Companion" line and takes the card out of the 100. The deck page shows the companion
beside the commander and has a "Rules you could use" panel (companions whose rule the deck meets or
nearly meets, Partner / Background / Friends forever / Doctor's companion options from the collection).
"Edit in Build a deck" (owner asked for it, Jan 1 2027) loads a deck tab into the builder; its Save sends one "Deck edit"
issue with every change, so lines can carry a count ("- in: 4 Plains", basics need no set) and "- commander: Name".
Unsaved changes stay in that browser (localStorage "deckDraft:<sheet>"). A refresh reopens the edit. "Copy for Claude" gives
him the full list to paste when he can't sign in to GitHub: make that deck tab match the pasted list. Precon tabs don't get the button.
When reviewing a deck, also flag any rules the owner could be taking advantage of - he has asked for this.
Only precons and decks whose Source starts "Built from owned cards" (Jodah, Najeela, Arahbo) physically
exist; list-only tabs (e.g. Elves, Yuna Bant) don't hold any cards. The deck page's "I'm putting this deck
together" / "I took this deck apart" button sends "- built: yes|no", which sets that Source line.
A built deck's "Pulled from" column says where each copy came from; a copy from the boxes ("Boxes"/"Loose")
or a precon doesn't empty a binder pocket. When building a deck, use free copies first (not ones in other
built decks), loose before precon copies.

The Final Fantasy starter decks (FF Cloud, FF Sephiroth) are taken apart (owner, Dec 31 2026): their cards are loose, file like any
other card, and can take a binder pocket. Those tabs are only the original lists.

## Deck from a list ("best available")
When the owner sends a decklist (e.g. an Arena list) and asks for it built from his collection: keep every
card he owns, replace each missing card with the closest owned card for the same job (same colours, legal
in the format; mana creatures/rocks for ramp, big non-Humans for Kinnan-style cheats, draw for draw,
counters/removal for interaction, duals for lands). Pick the strongest card even if another deck uses it -
he would rather decks share a card than play a weaker one. Add it as a list-only
"<Name> Commander" tab (Qty | Card | Set | Collector # | ... | Pulled from, Deck Info in K-L,
Source "List only (not built yet)") so he can edit it on the site, and tell him every swap.

## What's new
`changes.py` builds the What's new tab from the commit history of `mtg_collection.xlsx`, so the
commit message is what the owner reads there: write it for him, e.g. "Add 18 cards from the
Wild Things order" or "Remove Pyretic Ritual (given away)".

## Public repo: check before every push
Everything pushed here is public and stays in the history. Before pushing, look for anything
that shouldn't be public - full names of other people, contact details, addresses, what was paid
to someone, private notes - and ask the owner before pushing it.

## Reference data
Scryfall can't be reached from a Claude session. The workflow publishes the reference files
on the `data` branch (gzip): `mtg_lookup_1.csv.gz`, `scryfall_prices.json.gz`,
`scryfall_oracle_trimmed.json.gz`, `card_images.json.gz`, plus `prices_history.json`.
Get them with: `git fetch --depth 1 origin data && git archive origin/data | tar -x -C /tmp/ref`

## Physical storage and the Put away tab
`putaway.py` holds the storage layout (from the owner's photos, Dec 20 2026) and works out each
card's exact spot (`storage_spot`), used by the Put away tab and the deck "Where it is" view:
- Box 1: Red, Blue, Green, White, Black columns; each runs front to back by set section, newest set
  first (Star Trek at the front), Other at the back; mythics, then rares, then uncommons, each Z -> A by name.
- Box 2: Multi/Hybrid (set sections like Box 1), Colorless and Lands (uncommons+, then a Common
  divider), precon deck boxes behind. No Casual section (dropped Dec 21 2026): casual-only cards file
  like any other card. Temur Roar and Witherbloom Pestilence sit at the back of Box 1.
- Commons drawers: Green, White, Black, Blue, Red, Multi/Hybrid (set sections inside, newest first;
  MSH is a section in each) and Star Trek (all colours). Commons from sets without a section go in the
  Other box, by colour (Red, Blue, Green, White, Black), each Z -> A; gold / hybrid ones go at the back of the
  Multi/Hybrid drawer. Commons are NOT split into Standard and Modern non-Standard any more (Dec 26 2026).
- A set's companion / Commander / bonus cards file in that set's section whatever their legality
  (TRC with Star Trek, FIC/FCA with FIN, MSC and MAR with MSH, SOC/SOA with SOS, TLE with TLA, ...): see
  SECTION_ALIAS. New set sections go in PHYS_SECTIONS (build_catalog.py); the order comes from release dates.
The Put away tab lists every physical move since `putaway_state.json` "since" (cards added, deck
swaps, binder pockets, cards traded away), worked out from the git history of the workbook.
"Everything is put away" on the site opens an issue "Put away: done" and putaway.yml moves "since"
forward; "Re-filing is done" sets "refile_done" (hides the one-off list of cards that move because the
layout rules changed). Pull before editing putaway_state.json.
`putaway_state.json` "binder_later" lists new printings ("SET NUM") that qualify for the binder but have no
pocket yet; the tab keeps them in the Binder later stack. Remove an entry once its pocket is on the binder sheet.
The Chocobo Binder was re-sorted A-Z by OFFICIAL card name on Dec 27 2026 (owner's choice: Scotty files as Arcum
Dagsson). After a full re-sort set "binder_resort" to the time, so pocket-to-pocket moves aren't listed one by one.
The Dec 27 re-sort was done in the real binder too (owner, Dec 29), so "binder_since" holds that time: binder pockets are compared with
that day's layout even though "since" is older. It is ignored once "since" passes it. Set it again after any later full re-sort he has done.
Cards in the display windows on the box fronts stay out of the binder and the piles: putaway_state.json "display" (SET NUM), and the
"Featured on the box" line in the Chocobo Binder panel. Update both when he changes the windows (Dec 30: ten windows, all filled).
Binder rule (owner, Dec 29 2026): a card needs $1 or more; when a colour is full, a new card goes in only if it is worth more than the
cheapest card there at today's prices, and that cheapest card comes out. It takes a pocket as close to its A-Z spot as possible.
Dec 31 2026: every binder section re-sorted A-Z again; he finished the real binder that afternoon, so "binder_since" is set to then.
Before a price decides a binder swap, compare it with the card's median in prices_history.json (data branch; cents, one row per date): the feed
sometimes jumps by exactly a dollar or two for a cheap card (Greenhouse Propagator FRA 104 $0.24 -> $2.24, Asgardian Citadel MSH 258 $0.19 -> $1.01,
Dec 2026). If it is far above the median, or a regular copy costs much more than its foil, check TCGplayer first and don't use the spike.
A pocket whose card is pulled into a built deck stays reserved and empty (owner, Dec 31 2026): don't offer it to another card or count it as free space.
