---
name: scrape-divar-houses
description: Scrape Divar house-for-sale listings for any Iranian city/area (apartments + residential villas, excluding garden-villas & land) and save one house per row to Excel with full attributes, Persian price-in-words, sorting, district filtering, and natural-language filters. Use when the user wants to collect/refresh house prices and options from Divar, or troubleshoot this scraper.
---

# Scrape Divar Houses (any city / area)

Collects house-for-sale listings (apartments + residential villa-houses) for any Iranian
city — optionally narrowed to a district/area — from Divar's public API and writes one
house per row to an `.xlsx` in the `Results/` folder. Garden-villas (باغ‌ویلا) and bare
land are excluded. Project folder: `D:\Mobin\Automation Programs\Divar House Scraper`.

## Run it

Easiest — the portable launcher bootstraps Python + deps, then asks where / how many /
optional filters:

```powershell
cd "D:\Mobin\Automation Programs\Divar House Scraper"
.\run.bat          # Windows (run.sh on macOS/Linux)
```

Or drive it directly:

```powershell
$env:PYTHONIOENCODING="utf-8"               # so Persian prints cleanly on Windows
py -3 divar_scraper.py --city tehran --max 500 --sort price --order desc
py -3 divar_scraper.py --city "غرب تهران" --filter "area 100-150, 2 rooms, with parking"
```

- No `--city` ⇒ interactive prompts (location, count menu, optional filters). Output is
  `Results/<City>[ - <area>] - <date>.xlsx` (e.g. `Results/Tehran - غرب - 2026-06-12.xlsx`).
- `--city` accepts a city or "area city" / "city area" (e.g. `"غرب تهران"`, `"karaj gohardasht"`).
- `--filter "…"` free-form: price/area/rooms/year ranges + elevator/parking (EN or FA).
- `--max N` caps houses (default 500); interactive menu offers 10/50/200/500.
- `--sort KEY[,KEY2]` keys: price, ppm, area, year, rooms, type, neighborhood, floor.
- `--order asc|desc` (default desc). The sheet also ships with Excel AutoFilter.

## How it works (for troubleshooting)

- **Location (`resolve_location`):** `GET /v8/places/cities` → match slug/Persian name to
  a `city_id`. For an area, `GET /v8/places/cities/{id}/districts` and pass chosen ids as
  `search_data.form_data.data.districts.repeated_string.value`. Logic, same for every city:
  - plain area name → `match_districts` (pick list if several);
  - a **direction** (west/east/north/south/central, EN or FA) → `apply_direction` selects
    the geographic share (~`DIR_FRACTION`) of districts by **centroid lat/long** — NOT by
    name. So "tehran north" = نیاوران/دربند/جماران, not names containing شمالی.
  - direction + named area → prefer the proper directional district (تهرانپارس غربی), else
    the geographic side of that area.
  - a real name containing a direction word (شهرک غرب) resolves as that exact district.
  Any area works for any city (e.g. فردیس is its own city; گوهردشت is a Karaj district).
- **Filters:** `parse_filters()` reads a free-form string into row predicates applied
  after scraping (price/area/rooms/year ranges, elevator/parking). It echoes what it
  understood; sparse data means a filter can shrink results.
- **Categories:** `apartment-sell` + `house-villa-sell` (NOT `residential-sell`, which
  also pulls land). `plot-old` (land/کلنگی) is intentionally skipped.
- **Garden-villa filter (`is_garden_villa`):** runs on the list response (title +
  neighborhood) before fetching details, **content-only and identical for every city** —
  no place/zone lists, no per-city branches. Drops listings matching `GARDEN_KEYWORDS`
  (باغویلا/ویلاباغ/باغچه/جنگلی/ییلاقی/مشجر…), `باغ`+number (orchard), or a standalone «باغ»
  word — except names in `BAGH_EXEMPT` (باغستان/باغ‌فردوس/چهارباغ). Apartments are never
  filtered. Tune the lists at the top of the script.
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
