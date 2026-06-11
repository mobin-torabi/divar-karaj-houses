# Divar Karaj Houses Scraper

Collects **residential-for-sale** listings (apartments, villas/houses, and land) in
**Karaj** from [Divar](https://divar.ir) and writes one house per row to an Excel
file, capturing as many attributes as Divar exposes per listing.

## What it captures

Per listing (one row):

| Field | Notes |
|-------|-------|
| Title | Listing headline |
| Neighborhood | محله |
| Property type | Apartment / Villa-House / Land |
| Area (m²) / Land area (m²) | متراژ / متراژ زمین |
| Year built | ساخت (Persian/solar year) |
| Rooms | اتاق |
| Total price (Toman) | قیمت کل / قیمت ملک |
| Price per m² (Toman) | قیمت هر متر |
| Floor, Floor no, Total floors, Units per floor | parsed from "۳ از ۵" + building spec rows |
| Elevator / Parking / Storage / Balcony | Yes / No |
| Parking count, Toilets count, Bathrooms count | numeric |
| Bathroom, Cooling, Heating, Hot water, Floor material | e.g. فرنگی, کولر آبی, شوفاژ, پکیج, سرامیک |
| Kitchen, Facade, Orientation, Deed type, Occupancy, Renovated, Loan | when present |
| Building type, Pool, Pool type, Yard, Jacuzzi, Sauna | villa/land listings |
| Description | full listing text |
| URL, Token | link back to the listing |
| Scraped at | timestamp |

Most of the detailed specs live in Divar's **"ویژگی‌ها و امکانات" (Features & Amenities)
modal**, which the scraper opens and parses. Not every seller fills every field, so
sparse columns are normal — the scraper captures whatever each listing exposes, and
adds any unmapped spec as an extra column automatically.

## How it works

- **List API** — `POST https://api.divar.ir/v8/postlist/w/search` with
  `city_ids:["2"]` (Karaj) and category `residential-sell`, paginated via the
  response's `pagination.data`.
- **Detail API** — `GET https://api.divar.ir/v8/posts-v2/web/{token}` for the full
  spec table of each listing.

No login or API key is required — these are Divar's public web endpoints. A 1-second
pause between requests keeps the load polite.

## Setup

```powershell
py -3 -m pip install -r requirements.txt
```

## Usage

```powershell
py -3 divar_karaj_scraper.py                 # default: ~500 listings
py -3 divar_karaj_scraper.py --max 100       # custom cap
py -3 divar_karaj_scraper.py --all           # everything Divar will paginate
py -3 divar_karaj_scraper.py --out houses.xlsx
```

Output defaults to `karaj_houses_YYYY-MM-DD.xlsx` in the current folder. The sheet
is right-to-left with a frozen, styled header row.

## Notes

- Years are Persian solar (Shamsi) years as shown on Divar (e.g. `1400` = ~2021).
- Prices are in **Toman** (as displayed on Divar).
- Divar's API shape can change over time; if extraction breaks, re-inspect the
  `GROUP_INFO_ROW`, `UNEXPANDABLE_ROW`, and `GROUP_FEATURE_ROW` widgets on a detail
  page.
