---
name: scrape-divar-karaj
description: Scrape Divar house-for-sale listings for any Iranian city (apartments + residential villas, excluding garden-villas & land) and save one house per row to Excel with full attributes, Persian price-in-words, and sorting. Use when the user wants to collect/refresh house prices and options from Divar for a city, or troubleshoot this scraper.
---

# Scrape Divar Houses (any city)

Collects house-for-sale listings (apartments + residential villa-houses) for any Iranian
city from Divar's public API and writes one house per row to an `.xlsx`. Garden-villas
(باغ‌ویلا) and bare land are excluded.

## Run it

Easiest — the portable launcher bootstraps Python + deps, then prompts for the city:

```powershell
cd "D:\Mobin\Automation Programs\Divar Karaj Houses"
.\run.bat          # Windows (run.sh on macOS/Linux)
```

Or drive it directly:

```powershell
$env:PYTHONIOENCODING="utf-8"               # so Persian prints cleanly on Windows
py -3 divar_scraper.py --city tehran --max 500 --sort price --order desc
```

- No `--city` ⇒ interactive prompt (English slug or Persian name). Output is
  `<City> - <date>.xlsx` (e.g. `Tehran - 2026-06-12.xlsx`).
- `--max N` caps the number of houses (default 500); `--all` paginates everything.
- `--sort KEY[,KEY2]` keys: price, ppm, area, year, rooms, type, neighborhood, floor.
- `--order asc|desc` (default desc). The sheet also ships with Excel AutoFilter, so the
  user can re-sort/filter by any column inside Excel.

## How it works (for troubleshooting)

- **City lookup:** `GET https://api.divar.ir/v8/places/cities` → match the user's slug or
  Persian name to a `city_id` (Karaj=2, Tehran=1, Mashhad=3, …). `--city` or the prompt.
- **Categories:** `apartment-sell` + `house-villa-sell` (NOT `residential-sell`, which
  also pulls land). `plot-old` (land/کلنگی) is intentionally skipped.
- **Garden-villa filter:** runs on the list response (title + neighborhood) before
  fetching details. Drops listings matching `GARDEN_KEYWORDS` (باغویلا/ویلاباغ/باغچه…,
  applied for every city) or `باغ` + a number (orchard); the place-name `GARDEN_ZONES`
  list (کردان/سهیلیه/زعفرانیه/تهراندشت/سرخاب…) is Karaj-specific and applied only when
  the city is Karaj. Apartments are never filtered. Tune these lists at the top of the script.
- **List:** `POST https://api.divar.ir/v8/postlist/w/search`
  body `{"city_ids":["<id>"],"search_data":{"form_data":{"data":{"category":{"str":{"value":"<cat>"}}}}}}`.
  Tokens at `list_widgets[].data.action.payload.token`; web_info (title, district) is in
  the same payload. Next page: send back `pagination.data` as `pagination_data`.
- **Detail:** `GET https://api.divar.ir/v8/posts-v2/web/{token}`. Most specs are in the
  **"ویژگی‌ها و امکانات" modal** found at `…action.payload.modal_page.widget_list`:
  - `GROUP_INFO_ROW.items` → متراژ (area), ساخت (year), اتاق (rooms)
  - `UNEXPANDABLE_ROW` → price, price/m², طبقه (floor), سند (deed), جهت, نما, آشپزخانه, counts…
  - `FEATURE_ROW` / `GROUP_FEATURE_ROW` → carry a stable `icon.icon_name` (ELEVATOR,
    PARKING, BALCONY, SNOWFLAKE=cooling, SUNNY=heating, TEXTURE=floor, WC=bathroom,
    THERMOMETER=hot water). A missing feature shows as title "… ندارد" → No.
  - `BREADCRUMB.parent_items[-1]` → category slug → property type
  - `DESCRIPTION_ROW.text` → description
- **Price-in-words:** `num2fawords.words(toman) + " تومان"`, written into the
  `Total price (words)` / `Price per m2 (words)` columns.

## Common breakage

- **Empty results / "نیاز به بروزرسانی"**: the old `web-search` endpoint is dead; use
  `postlist/w/search` (already the case here).
- **Garbled Persian in console**: set `$env:PYTHONIOENCODING="utf-8"`. The Excel file
  itself is always correct.
- **Too many/few garden-villas filtered**: adjust `GARDEN_KEYWORDS` / `GARDEN_ZONES`.
- **Blank price-words columns**: `py -3 -m pip install num2fawords`.
- **Missing fields**: Divar changed a widget shape — re-inspect a detail page's widget
  types (and the feature modal) and update `KNOWN_SPECS` / `FEATURE_ICON_MAP`.
