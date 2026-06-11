# Divar Karaj Houses Scraper

Collects **house-for-sale** listings — apartments and **residential** villa-houses — in
**Karaj** from [Divar](https://divar.ir) and writes one house per row to an Excel
file, capturing as many attributes as Divar exposes per listing. Garden-villas
(باغ‌ویلا) and bare land are excluded.

## What it captures

Per listing (one row):

| Field | Notes |
|-------|-------|
| Title | Listing headline |
| Neighborhood | محله |
| Property type | Apartment / Villa-House |
| Area (m²) / Land area (m²) | متراژ / متراژ زمین |
| Year built | ساخت (Persian/solar year) |
| Rooms | اتاق |
| Total price (Toman) + **(words)** | قیمت کل, plus a Persian words column (e.g. «چهار میلیارد و نهصد میلیون تومان») |
| Price per m² (Toman) + **(words)** | قیمت هر متر, plus a Persian words column |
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

## What's included / excluded

- ✅ **Apartments** (`apartment-sell`) — آپارتمان، پنت‌هاوس، برج
- ✅ **Residential villa-houses** (`house-villa-sell`) — خانه/ویلای مسکونی in the city
- ❌ **Garden-villas** (باغ‌ویلا) — filtered out by title/neighborhood signals, because
  Divar has no structured field separating them from residential villas. The keyword
  and zone lists (`GARDEN_KEYWORDS`, `GARDEN_ZONES`) are at the top of the script and
  easy to tune.
- ❌ **Bare land / old buildings** (`plot-old`) — not fetched.

## How it works

- **List API** — `POST https://api.divar.ir/v8/postlist/w/search` with
  `city_ids:["2"]` (Karaj) and categories `apartment-sell` + `house-villa-sell`,
  paginated via the response's `pagination.data`. The garden-villa filter runs on the
  list response (title + neighborhood) **before** fetching details, so it's cheap.
- **Detail API** — `GET https://api.divar.ir/v8/posts-v2/web/{token}` for the full
  spec table, including the "ویژگی‌ها و امکانات" modal.

No login or API key is required — these are Divar's public web endpoints. A 1-second
pause between requests keeps the load polite.

## Setup

```powershell
py -3 -m pip install -r requirements.txt
```

## Usage

```powershell
py -3 divar_karaj_scraper.py                      # ~500 houses, sorted by price desc
py -3 divar_karaj_scraper.py --max 100            # custom cap
py -3 divar_karaj_scraper.py --all                # everything Divar will paginate
py -3 divar_karaj_scraper.py --sort area --order asc
py -3 divar_karaj_scraper.py --sort type,price    # multi-key sort
py -3 divar_karaj_scraper.py --out houses.xlsx
```

**Sorting** — `--sort` accepts one or more comma-separated keys and `--order asc|desc`:

| key | sorts by |
|-----|----------|
| `price` | Total price |
| `ppm` | Price per m² |
| `area` | Area |
| `year` | Year built |
| `rooms` | Rooms |
| `type` | Property type |
| `neighborhood` | Neighborhood |
| `floor` | Floor number |

You can also just **open the `.xlsx` and click the filter arrow on any column header**
to sort/filter interactively in Excel — the sheet ships with AutoFilter enabled.

Output defaults to `karaj_houses_YYYY-MM-DD.xlsx` in the current folder. The sheet
is right-to-left with a frozen, styled header row.

## Notes

- Years are Persian solar (Shamsi) years as shown on Divar (e.g. `1400` = ~2021).
- Prices are in **Toman** (as displayed on Divar).
- Divar's API shape can change over time; if extraction breaks, re-inspect the
  `GROUP_INFO_ROW`, `UNEXPANDABLE_ROW`, and `GROUP_FEATURE_ROW` widgets on a detail
  page.
