# Divar House Scraper

Collects **house-for-sale** listings — apartments and **residential** villa-houses — for
**any Iranian city** on [Divar](https://divar.ir) and writes one house per row to an
Excel file, capturing as many attributes as Divar exposes per listing. Garden-villas
(باغ‌ویلا) and bare land are excluded.

**Just want to run it?** Double-click **`run.bat`** (Windows) — it installs everything it
needs the first time, then asks which city and produces `<City> - <date>.xlsx`. See
[Quick start](#quick-start--portable).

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
- ❌ **Garden-villas / orchards** (باغ‌ویلا، باغ، جنگلی، ییلاقی …) — filtered out
  aggressively by title/neighborhood signals, because Divar has no structured field
  separating them from residential villas. Universal `GARDEN_KEYWORDS` + a standalone
  «باغ» rule catch gardens everywhere (with a `BAGH_EXEMPT` list so legitimate
  «باغ»-named neighborhoods like باغستان / باغ‌فردوس are kept); the place-name
  `GARDEN_ZONES` list is Karaj-specific. All are at the top of the script and easy to tune.
- ❌ **Bare land / old buildings** (`plot-old`) — not fetched.

## How it works

- **City lookup** — `GET https://api.divar.ir/v8/places/cities`; your input (English slug
  or Persian name) is matched to a `city_id` (e.g. Karaj = `2`, Tehran = `1`).
- **List API** — `POST https://api.divar.ir/v8/postlist/w/search` with the chosen
  `city_ids` and categories `apartment-sell` + `house-villa-sell`, paginated via the
  response's `pagination.data`. The garden-villa filter runs on the list response
  (title + neighborhood) **before** fetching details, so it's cheap.
- **Detail API** — `GET https://api.divar.ir/v8/posts-v2/web/{token}` for the full
  spec table, including the "ویژگی‌ها و امکانات" modal.

No login or API key is required — these are Divar's public web endpoints. A 1-second
pause between requests keeps the load polite.

## Quick start (portable)

No setup needed — the launcher bootstraps Python and all dependencies itself:

- **Windows:** double-click **`run.bat`**
- **macOS / Linux:** `./run.sh`

On first run it locates Python (and on Windows, offers to install it via `winget` if
missing), creates a local `.venv`, installs the dependencies, then asks three things:

```
Where? (city, optionally an area — e.g.  tehran  /  غرب تهران  /  karaj gohardasht ):
Limit to an area within <city>? (Enter = whole city, or type an area):
How many listings to fetch?
   1) 10
   2) 50
   3) 200
   4) 500  (maximum)
Any filters? (e.g. 'price under 5 billion, area 100-150 m2, 2 rooms, با پارکینگ' — or Enter to skip):
```

It then writes the spreadsheet into the **`Results/`** folder as
`<City>[ - <area>] - <date>.xlsx` (e.g. `Results/Tehran - غرب - 2026-06-12.xlsx`).
Later runs reuse the `.venv` and start instantly.

### Location is smart

- Type a **city** (`tehran`, `کرج`, `mashhad`) — or a **city + area** in either order
  (`غرب تهران`, `Tehran West`, `karaj gohardasht`, `کرج گوهردشت`).
- English compass words (`west/east/north/south`) are translated, so `Tehran West`
  finds the غرب districts (شهرک غرب، تهرانپارس غربی…) and lets you pick one or all.
- If an area matches several districts you get a numbered list (pick some, or `a` = all).
- `فردیس` (Fardis) is its own city on Divar, so it just works as a city.

### Filters are free-form

Type a plain-language description and it extracts what it can (English or Persian):

| You type | Understood |
|----------|-----------|
| `price under 5 billion` | price ≤ 5,000,000,000 Toman |
| `بین ۳ تا ۵ میلیارد` | price 3–5 billion Toman |
| `area between 100 and 150 m2` | area 100–150 m² |
| `بالای ۱۲۰ متر` | area ≥ 120 m² |
| `2 rooms` / `سه خوابه` | rooms 2 / rooms 3 |
| `built after 1400` / `نوساز` | year ≥ 1400 |
| `with parking` / `بدون آسانسور` | parking = yes / elevator = no |

Filters are applied to the scraped rows (it prints e.g. *"Filters matched 18 of 200"*).

## Advanced usage (command line)

```powershell
py -3 divar_scraper.py                                  # fully interactive
py -3 divar_scraper.py --city tehran                    # skip the prompts
py -3 divar_scraper.py --city "غرب تهران" --max 200
py -3 divar_scraper.py --city "karaj gohardasht" --filter "area 90-140, 2 rooms"
py -3 divar_scraper.py --city shiraz --all              # everything Divar will paginate
py -3 divar_scraper.py --city isfahan --sort area --order asc
py -3 divar_scraper.py --city karaj --out myfile.xlsx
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

Output defaults to `Results/<City>[ - <area>] - YYYY-MM-DD.xlsx`. The sheet is
right-to-left with a frozen, styled header row. If the target file is open in Excel, the
scraper saves to a timestamped copy instead of failing.

## Notes

- Years are Persian solar (Shamsi) years as shown on Divar (e.g. `1400` = ~2021).
- Prices are in **Toman** (as displayed on Divar).
- Divar's API shape can change over time; if extraction breaks, re-inspect the
  `GROUP_INFO_ROW`, `UNEXPANDABLE_ROW`, and `GROUP_FEATURE_ROW` widgets on a detail
  page.
