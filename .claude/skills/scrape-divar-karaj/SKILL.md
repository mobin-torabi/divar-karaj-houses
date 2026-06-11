---
name: scrape-divar-karaj
description: Scrape Divar residential-for-sale listings in Karaj (apartments, villas, land) and save one house per row to Excel with full attributes. Use when the user wants to collect/refresh Karaj house prices and options from Divar, or troubleshoot this scraper.
---

# Scrape Divar Karaj Houses

Collects residential-for-sale listings in Karaj from Divar's public API and writes
one house per row to an `.xlsx`.

## Run it

```powershell
cd "D:\Mobin\Automation Programs\Divar Karaj Houses"
py -3 -m pip install -r requirements.txt   # first time only
$env:PYTHONIOENCODING="utf-8"               # so Persian prints cleanly on Windows
py -3 divar_karaj_scraper.py --max 500 --out "karaj_houses_$(Get-Date -Format yyyy-MM-dd).xlsx"
```

- `--max N` caps the number of listings (default 500).
- `--all` paginates everything Divar will serve.
- Output defaults to `karaj_houses_YYYY-MM-DD.xlsx`.

## How it works (for troubleshooting)

- **City:** Karaj = id `2` (from `GET https://api.divar.ir/v8/places/cities`).
- **List:** `POST https://api.divar.ir/v8/postlist/w/search`
  body `{"city_ids":["2"],"search_data":{"form_data":{"data":{"category":{"str":{"value":"residential-sell"}}}}}}`.
  Tokens are at `list_widgets[].data.action.payload.token`. Next page: send back
  `pagination.data` as `pagination_data`; stop when `pagination.has_next_page` is false.
- **Detail:** `GET https://api.divar.ir/v8/posts-v2/web/{token}`. Fields live in
  `sections[].widgets[]`:
  - `GROUP_INFO_ROW.items` → متراژ (area), ساخت (year), اتاق (rooms)
  - `UNEXPANDABLE_ROW` → قیمت کل/قیمت ملک (price), قیمت هر متر (price/m²), طبقه (floor), سند (deed)
  - `GROUP_FEATURE_ROW.items` → آسانسور/پارکینگ/انباری/بالکن (a missing feature shows
    as title "… ندارد" — `normalize_feature` handles this → No)
  - `BREADCRUMB.parent_items[-1]` → category slug → property type
  - `DESCRIPTION_ROW.text` → description

## Common breakage

- **Empty results / "نیاز به بروزرسانی"**: the old `web-search` endpoint is dead; use
  `postlist/w/search` (already the case here).
- **Garbled Persian in console**: set `$env:PYTHONIOENCODING="utf-8"`. The Excel file
  itself is always correct.
- **Missing fields**: Divar changed a widget shape — re-inspect a detail page's widget
  types and update `KNOWN_SPECS` / `KNOWN_FEATURES` in `divar_karaj_scraper.py`.
