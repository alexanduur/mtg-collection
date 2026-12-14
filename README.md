# mtg-collection

Magic Card Collection — website: https://alexanduur.github.io/mtg-collection/

- `mtg_collection.xlsx` is the master copy of the collection. Every change starts from this file.
- `build_catalog.py` turns it into the website (Collection, My decks, Build a deck, Chocobo Binder, Prices).
- `.github/workflows/build.yml` rebuilds and publishes the site whenever the spreadsheet changes, and once a day for fresh prices.
- The `data` branch holds the daily price history and the Scryfall reference files. It is rewritten on every run.

Card data, images and prices come from [Scryfall](https://scryfall.com). Magic: The Gathering is © Wizards of the Coast; this is an unofficial fan page.
