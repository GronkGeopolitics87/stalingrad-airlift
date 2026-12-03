# Stalingrad Airlift Map

An interactive map and charts of the German airlift to the Sixth Army encircled at Stalingrad (November 1942 to February 1943), built in Python with plotly from one sourced data workbook.

What it shows:

- **The map:** who held the ground by date, the pocket's outline as it shrank, airfields and places, and NATO-style unit symbols.
- **The charts:** tons delivered against what was needed, aircraft sent against the serviceable fleet, supply by commodity, ammunition stocks, and the order of battle.

Every record carries its source, page, tier, confidence and a conflict flag. Where sources disagree, both values are kept rather than resolved.

## Run it

```bash
pip3 install pandas numpy plotly openpyxl
python3 airlift_lesson7.py
```

This writes `airlift_all.html` (the full page), `airlift_dashboard.html`, `airlift_chart2.html` and `supply_gaps.csv`, then opens the page in your browser. The HTML files are not stored in this repo; they are rebuilt from the workbook each time. At startup the script checks that the workbook has every sheet and column it needs, and lists anything missing.

## Files

- `airlift_lesson7.py`: the single script.
- `airlift_database.xlsx`: the single data workbook. Its `README` sheet describes each sheet; the main ones are:
  - `master` and `supply`: airlift and supply records
  - `orbat` and `unit_positions`: units and where they were
  - `control_points` and `pocket_estimates`: who held what, by date
  - `sources`: the citation list
- `supply_gaps.csv`: what the workbook holds for each commodity, written by the script.

## Sources

The `sources` sheet lists 62 sources by tier:

- **Tier 1: primary.** Luftwaffe and Sixth Army records, the diaries of Richthofen, Pickert and Fiebig, the KTB Sonderstab Milch, Morzik's reports.
- **Tier 2: scholarship.** Hayward, *Stopped at Stalingrad*; Glantz and House; Bergstrom; Forsyth; the German official history; and others.
- **Tier 3: web, video and reference.** The TIKhistory *Battlestorm Stalingrad* series, web articles, OpenStreetMap, Wikidata, Natural Earth.

Rights in these works stay with their authors and publishers. This repo cites figures with source and page. It does not include copies of the books, PDFs or map images.

Some positions are **digitised by eye from published maps**: Hayward's Maps 5-7 (`hayward_maps`), Osprey's *Atlas of the Eastern Front* Map 59 and a German pocket map (`pocket_estimates`, `pocket_alt`). These are traced coordinates with stated position errors, not copies of the maps. Whether such tracings may be redistributed has not been confirmed. If you hold rights in any of this material and want it changed or removed, please open an issue.

## Known gaps

- **`country_status` is unsourced.** It is an approximate who-controlled-what table for the whole theatre, drawn on modern borders, and still needs citations.
- **Approximate colours.** The `palette` colours approximate the Hearts of Iron 4 map colours by eye; they were not read from the game files.
