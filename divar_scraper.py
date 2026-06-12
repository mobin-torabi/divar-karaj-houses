"""
Divar Karaj house scraper (apartments + residential villa-houses).

Collects residential dwelling sale listings in Karaj (city id 2) from Divar's
public API and writes one house per row to an .xlsx, capturing as many
attributes as Divar exposes. Garden-villas (باغ‌ویلا) and bare land are excluded.

Usage:
    py -3 divar_karaj_scraper.py                         # ~500 listings, sorted by price desc
    py -3 divar_karaj_scraper.py --max 100
    py -3 divar_karaj_scraper.py --all
    py -3 divar_karaj_scraper.py --sort area --order asc
    py -3 divar_karaj_scraper.py --sort type,price       # multi-key

Sort keys: price, ppm, area, year, rooms, type, neighborhood, floor
(You can also just open the .xlsx and use Excel's column filter arrows to
re-sort by any column interactively.)
"""

import argparse
import json
import re
import sys
import time
from collections import Counter
from datetime import datetime

import requests

# Windows consoles default to cp1252; ensure Persian text prints cleanly.
try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    sys.stdin.reconfigure(encoding="utf-8")
except Exception:
    pass

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

try:
    from num2fawords import words as _fa_words
except ImportError:
    _fa_words = None

# --------------------------------------------------------------------------- #
# Config
# --------------------------------------------------------------------------- #
# City is chosen at runtime (via --city or an interactive prompt).
KARAJ_SLUG = "karaj"                # the garden-villa zone list below is Karaj-specific
# Residential dwellings only: apartments + houses/villas. Garden-villas are
# filtered out below; bare land (plot-old) is not fetched at all.
CATEGORIES = ["house-villa-sell", "apartment-sell"]
APARTMENT_CATEGORY = "apartment-sell"   # never garden-filtered
CITIES_URL = "https://api.divar.ir/v8/places/cities"
LIST_URL = "https://api.divar.ir/v8/postlist/w/search"
DETAIL_URL = "https://api.divar.ir/v8/posts-v2/web/{token}"
POST_URL = "https://divar.ir/v/{token}"
HEADERS = {"User-Agent": "Mozilla/5.0", "Content-Type": "application/json"}
REQUEST_PAUSE = 1.0
TIMEOUT = 30
RETRIES = 3
FEATURE_MODAL_TITLE = "ویژگی‌ها و امکانات"

# --- Garden-villa exclusion (applied to house-villa listings only) ---------- #
# Goal: keep apartments + detached/residential villa-houses (خانه ویلایی), and drop
# anything garden/orchard/recreational (باغ‌ویلا) as aggressively as possible.
# Divar has no structured field for this, so we read title/neighborhood signals.
# These lists are universal (apply to every city) — tune as needed.
GARDEN_KEYWORDS = ["باغویلا", "ویلاباغ", "باغچه", "خانهباغ", "خونهباغ",
                   "ویلاجنگلی", "باغجنگلی", "خانهجنگلی", "جنگلی", "ویوجنگل",
                   "مشجر", "ییلاقی", "ییلاق", "تفریحی", "کشاورزی", "ویلاییباغ",
                   "باغویلایی", "زمینکشاورزی", "باغمشجر"]
# Place-name zones that are garden-villa hotspots near Karaj. These are NOT applied
# to other cities (e.g. زعفرانیه / چهارباغ are residential elsewhere).
GARDEN_ZONES = ["کردان", "سهیلیه", "زعفرانیه", "تهراندشت", "سرخاب",
                "سعیدآباد", "چهارباغ", "کردزار", "کرشته", "آدران", "والیان"]
GARDEN_BARE = re.compile(r"باغ[0-9۰-۹]")   # e.g. "باغ ۵۰۰۰ متری" (an orchard, not a house)
# A standalone "باغ" word (e.g. "فروش باغ", "باغ ویلا") almost always means a garden —
# but several legitimate residential neighborhoods contain "باغ"; don't drop those.
GARDEN_WORD = re.compile(r"(?:^|[\s‌])باغ(?:[\s‌]|$|[0-9۰-۹])")
BAGH_EXEMPT = ["باغستان", "باغفردوس", "باغفیض", "چهارباغ", "باغ ملک", "باغملک"]

# Interactive "how many?" menu options. 500 is the maximum.
MAX_LISTINGS = 500
COUNT_OPTIONS = [10, 50, 200, 500]

# --- Spam price guard ------------------------------------------------------- #
# Drop listings with absurd total prices (placeholders like 1,000 Toman or
# spam like 110 trillion). Rows with no price (negotiable) are kept.
MIN_PRICE = 100_000_000           # 100 million Toman
MAX_PRICE = 2_000_000_000_000     # 2 trillion Toman

# Persian/Arabic digits -> ASCII
_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")

KNOWN_SPECS = {
    "متراژ": ("Area (m2)", "int"),
    "متراژ زمین": ("Land area (m2)", "int"),
    "ساخت": ("Year built", "int"),
    "اتاق": ("Rooms", "rooms"),
    "اتاق‌ها": ("Rooms", "rooms"),
    "قیمت کل": ("Total price (Toman)", "price"),
    "قیمت ملک": ("Total price (Toman)", "price"),
    "قیمت هر متر": ("Price per m2 (Toman)", "price"),
    "طبقه": ("Floor", "floor"),
    "تعداد واحد در طبقه": ("Units per floor", "int"),
    "تعداد کل طبقات ساختمان": ("Total floors", "int"),
    "جهت ساختمان": ("Orientation", "text"),
    "سند": ("Deed type", "text"),
    "نوع سند": ("Deed type", "text"),
    "نوع آشپزخانه": ("Kitchen", "text"),
    "نمای ساختمان": ("Facade", "text"),
    "وضعیت سکونت": ("Occupancy", "text"),
    "بازسازی‌ شده": ("Renovated", "text"),
    "بازسازی شده": ("Renovated", "text"),
    "تعداد سرویس بهداشتی": ("Toilets count", "int"),
    "تعداد پارکینگ": ("Parking count", "int"),
    "تعداد حمام": ("Bathrooms count", "int"),
    "وام": ("Loan", "text"),
    "نوع بنا": ("Building type", "text"),
    "نوع استخر": ("Pool type", "text"),
}

FEATURE_ICON_MAP = {
    "ELEVATOR": ("Elevator", None),
    "PARKING": ("Parking", None),
    "CABINET": ("Storage", None),
    "BALCONY": ("Balcony", None),
    "TEXTURE": ("Floor material", "جنس کف"),
    "WC": ("Bathroom", "سرویس بهداشتی"),
    "SNOWFLAKE": ("Cooling", "سرمایش"),
    "SUNNY": ("Heating", "گرمایش"),
    "THERMOMETER": ("Hot water", "تأمین‌کننده آب گرم"),
}

PERSIAN_FEATURE_MAP = {
    "حیاط": "Yard", "استخر": "Pool", "جکوزی": "Jacuzzi", "سونا": "Sauna", "وام": "Loan",
}

IGNORE_SPECS = {"تصویر ها برای همین ملک است؟"}

PROPERTY_TYPES = {
    "apartment-sell": "Apartment",
    "house-villa-sell": "Villa / House",
    "plot-old": "Land / Old building",
    "residential-sell": "Residential",
}

# Price columns get a Persian "in words" column inserted right after them.
PRICE_WORD_COLS = {
    "Total price (Toman)": "Total price (words)",
    "Price per m2 (Toman)": "Price per m2 (words)",
}

LEADING_COLS = [
    "Title", "Neighborhood", "Property type",
    "Area (m2)", "Land area (m2)", "Year built", "Rooms",
    "Total price (Toman)", "Total price (words)",
    "Price per m2 (Toman)", "Price per m2 (words)",
    "Floor", "Floor no", "Total floors", "Units per floor",
    "Elevator", "Parking", "Parking count", "Storage", "Balcony",
    "Bathroom", "Toilets count", "Bathrooms count",
    "Cooling", "Heating", "Hot water", "Floor material",
    "Kitchen", "Facade", "Orientation", "Deed type",
    "Occupancy", "Renovated", "Loan",
]
TRAILING_COLS = ["Description", "URL", "Token", "Scraped at"]
NEG_WORDS = ("ندارد", "نیست")

SORT_KEYS = {
    "price": "Total price (Toman)",
    "ppm": "Price per m2 (Toman)",
    "pricepermeter": "Price per m2 (Toman)",
    "area": "Area (m2)",
    "year": "Year built",
    "rooms": "Rooms",
    "type": "Property type",
    "neighborhood": "Neighborhood",
    "hood": "Neighborhood",
    "floor": "Floor no",
}


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def fa_to_en(s):
    return s.translate(_DIGITS) if isinstance(s, str) else s


def to_int(s):
    if s is None:
        return None
    digits = re.sub(r"\D", "", fa_to_en(str(s)))
    return int(digits) if digits else None


def clean_text(s):
    if not isinstance(s, str):
        return s
    s = re.sub(r"[‌‎‏‪-‮]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def price_words(toman):
    """Integer Toman -> Persian words, e.g. 4900000000 -> 'چهار میلیارد و نهصد میلیون تومان'."""
    if not isinstance(toman, int) or _fa_words is None:
        return None
    return _fa_words(toman) + " تومان"


def parse_floor(value):
    v = clean_text(fa_to_en(value or ""))
    nums = re.findall(r"\d+", v)
    floor_no = int(nums[0]) if len(nums) >= 1 else None
    total = int(nums[1]) if len(nums) >= 2 else None
    pretty = v.replace("از", "of") if v else None
    return pretty, floor_no, total


def yes_no(title):
    return "No" if any(clean_text(title).endswith(w) for w in NEG_WORDS) else "Yes"


def _norm(s):
    return re.sub(r"[\s‌‎‏﻿​]", "", s or "")


def is_garden_villa(title, district, apply_zones=True):
    """True if a house-villa listing looks like a garden-villa / orchard (to exclude).

    Keyword/orchard/bare-باغ signals are universal; the place-name zone list is
    Karaj-specific and only applied when apply_zones is True (i.e. city == Karaj)."""
    raw = f"{title or ''} {district or ''}"
    t = _norm(title) + "|" + _norm(district)
    if any(kw in t for kw in GARDEN_KEYWORDS):
        return True
    if GARDEN_BARE.search(t):
        return True
    if apply_zones and any(_norm(z) in t for z in GARDEN_ZONES):
        return True
    # standalone "باغ" word -> garden/orchard, unless it's an exempt residential name
    if GARDEN_WORD.search(raw):
        cleaned = t
        for ex in BAGH_EXEMPT:
            cleaned = cleaned.replace(_norm(ex), "")
        if "باغ" in cleaned:
            return True
    return False


# --------------------------------------------------------------------------- #
# Networking (with retries)
# --------------------------------------------------------------------------- #
def _request(session, method, url, **kw):
    last = None
    for attempt in range(RETRIES):
        try:
            r = session.request(method, url, timeout=TIMEOUT, **kw)
            r.raise_for_status()
            return r
        except Exception as e:
            last = e
            time.sleep(1.5 * (attempt + 1))
    raise last


def fetch_list_page(session, city_id, category, pagination_data=None):
    body = {
        "city_ids": [str(city_id)],
        "search_data": {"form_data": {"data": {"category": {"str": {"value": category}}}}},
    }
    if pagination_data:
        body["pagination_data"] = pagination_data
    return _request(session, "POST", LIST_URL, headers=HEADERS, data=json.dumps(body)).json()


def collect_tokens(session, city_id, max_items, apply_zones=True):
    """Collect (token, web_info) across categories, interleaving pages so both
    apartments and residential villas are represented. Garden-villas are filtered
    out (on title/neighborhood) before any detail fetch."""
    collected = []
    seen = set()
    # Per-category paging state.
    state = {c: {"cursor": None, "done": False} for c in CATEGORIES}

    while len(collected) < max_items and not all(s["done"] for s in state.values()):
        for category in CATEGORIES:
            s = state[category]
            if s["done"] or len(collected) >= max_items:
                continue
            data = fetch_list_page(session, city_id, category, s["cursor"])
            rows = [w for w in data.get("list_widgets", []) if w.get("widget_type") == "POST_ROW"]
            for w in rows:
                payload = w["data"].get("action", {}).get("payload", {})
                token = payload.get("token")
                if not token or token in seen:
                    continue
                wi = payload.get("web_info", {})
                if category != APARTMENT_CATEGORY and is_garden_villa(
                        wi.get("title", ""), wi.get("district_persian", ""), apply_zones):
                    continue
                seen.add(token)
                collected.append((token, wi))
                if len(collected) >= max_items:
                    break
            pag = data.get("pagination", {})
            if not pag.get("has_next_page"):
                s["done"] = True
            else:
                s["cursor"] = pag.get("data")
            time.sleep(REQUEST_PAUSE)
    return collected


def fetch_detail(session, token):
    return _request(session, "GET", DETAIL_URL.format(token=token),
                    headers={"User-Agent": HEADERS["User-Agent"]}).json()


# --------------------------------------------------------------------------- #
# City selection
# --------------------------------------------------------------------------- #
def fetch_cities(session):
    data = _request(session, "GET", CITIES_URL,
                    headers={"User-Agent": HEADERS["User-Agent"]}).json()
    return data.get("cities", [])


def match_cities(query, cities):
    """Match a user query (English slug or Persian name) against the city list."""
    q = query.strip().lower()
    qn = _norm(query)
    if not q:
        return []
    exact = [c for c in cities
             if c.get("slug", "").lower() == q or _norm(c.get("name", "")) == qn]
    if exact:
        return exact
    return [c for c in cities
            if q in c.get("slug", "").lower() or (qn and qn in _norm(c.get("name", "")))]


def prompt_count():
    """Ask how many listings to fetch (10 / 50 / 200 / 500, where 500 is the max)."""
    print("\nHow many listings to fetch?")
    for i, n in enumerate(COUNT_OPTIONS, 1):
        label = f"{n}" + ("  (maximum)" if n == MAX_LISTINGS else "")
        print(f"   {i}) {label}")
    while True:
        raw = input(f"Choose 1-{len(COUNT_OPTIONS)} [default {len(COUNT_OPTIONS)}]: ").strip().strip("﻿​")
        if raw == "":
            return MAX_LISTINGS
        if raw.isdigit():
            n = int(raw)
            if 1 <= n <= len(COUNT_OPTIONS):       # menu index
                return COUNT_OPTIONS[n - 1]
            if n in COUNT_OPTIONS:                  # typed the number itself
                return n
            if 0 < n < MAX_LISTINGS:                # any number under the max
                return n
        print("  Please choose 1, 2, 3 or 4.")


def choose_city(session, query):
    """Resolve a city interactively. Returns the chosen city dict."""
    cities = fetch_cities(session)
    while True:
        if not query:
            try:
                query = input("\nEnter the city (English slug or Persian name, "
                              "e.g.  karaj  /  تهران ): ")
            except EOFError:
                print("No city provided.", file=sys.stderr)
                sys.exit(1)
        query = query.strip().strip("﻿​‎‏").strip()
        matches = match_cities(query, cities)
        if not matches:
            print(f"  No city found matching '{query}'. "
                  f"Try the English slug, e.g. tehran, karaj, mashhad, shiraz, isfahan.")
            query = None
            continue
        if len(matches) == 1:
            c = matches[0]
            print(f"  -> {c['name']} ({c['slug']})")
            return c
        matches = matches[:20]
        print(f"  Multiple matches for '{query}':")
        for i, c in enumerate(matches, 1):
            print(f"    {i:>2}. {c['name']}  ({c['slug']})")
        sel = input("  Pick a number (or type a more specific name): ").strip()
        if sel.isdigit() and 1 <= int(sel) <= len(matches):
            c = matches[int(sel) - 1]
            print(f"  -> {c['name']} ({c['slug']})")
            return c
        query = sel or None


# --------------------------------------------------------------------------- #
# Detail parsing
# --------------------------------------------------------------------------- #
def find_feature_modal(obj):
    if isinstance(obj, dict):
        mp = obj.get("modal_page")
        if isinstance(mp, dict) and mp.get("title") == FEATURE_MODAL_TITLE and mp.get("widget_list"):
            return mp["widget_list"]
        for v in obj.values():
            found = find_feature_modal(v)
            if found:
                return found
    elif isinstance(obj, list):
        for v in obj:
            found = find_feature_modal(v)
            if found:
                return found
    return None


def collect_widgets(detail):
    widgets = []
    for section in detail.get("sections", []):
        widgets.extend(section.get("widgets", []))
    modal = find_feature_modal(detail)
    if modal:
        widgets.extend(modal)
    return widgets


def parse_detail(detail, token, web_info):
    specs, feature_vals, extras = {}, {}, {}
    description, property_type = None, None

    for w in collect_widgets(detail):
        wt = w.get("widget_type")
        d = w.get("data", {})

        if wt == "GROUP_INFO_ROW":
            for it in d.get("items", []):
                if it.get("title"):
                    specs.setdefault(clean_text(it["title"]), it.get("value"))

        elif wt == "UNEXPANDABLE_ROW":
            title = clean_text(d.get("title"))
            if title:
                specs[title] = d.get("value")

        elif wt in ("FEATURE_ROW", "GROUP_FEATURE_ROW"):
            items = d.get("items") if wt == "GROUP_FEATURE_ROW" else [d]
            for it in items:
                icon = (it.get("icon") or {}).get("icon_name")
                title = clean_text(it.get("title"))
                if not title:
                    continue
                if icon in FEATURE_ICON_MAP:
                    header, prefix = FEATURE_ICON_MAP[icon]
                    if prefix is None:
                        feature_vals[header] = yes_no(title)
                    else:
                        val = title[len(prefix):].strip() if title.startswith(prefix) else title
                        val = {"دارد": "Yes", "": "Yes", "ندارد": "No", "نیست": "No"}.get(val, val)
                        feature_vals[header] = val
                else:
                    base = title
                    for wd in NEG_WORDS + ("دارد",):
                        if base.endswith(wd):
                            base = base[: -len(wd)].strip()
                    extras[PERSIAN_FEATURE_MAP.get(base, base)] = yes_no(title)

        elif wt == "DESCRIPTION_ROW":
            if description is None:
                description = clean_text(d.get("text"))

        elif wt == "BREADCRUMB":
            items = d.get("parent_items", [])
            if items:
                last = items[-1]
                slug = (last.get("action", {}).get("payload", {})
                        .get("search_data", {}).get("form_data", {})
                        .get("data", {}).get("category", {}).get("str", {}).get("value"))
                property_type = PROPERTY_TYPES.get(slug) or clean_text(last.get("title"))

    row = {
        "Title": clean_text(web_info.get("title")),
        "Neighborhood": clean_text(web_info.get("district_persian")),
        "Property type": property_type,
        "Description": description,
        "URL": POST_URL.format(token=token),
        "Token": token,
        "Scraped at": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }

    for fa_title, raw in specs.items():
        if fa_title in IGNORE_SPECS:
            continue
        if fa_title in KNOWN_SPECS:
            header, kind = KNOWN_SPECS[fa_title]
            if kind in ("int", "price"):
                val = to_int(raw)
                if val is not None or header not in row:
                    row[header] = val
            elif kind == "rooms":
                row[header] = clean_text(fa_to_en(raw)) if raw else None
            elif kind == "floor":
                pretty, fno, tot = parse_floor(raw)
                row["Floor"] = pretty
                row["Floor no"] = fno
                if tot is not None:
                    row.setdefault("Total floors", tot)
            else:
                row[header] = clean_text(fa_to_en(raw))
        else:
            extras[fa_title] = clean_text(fa_to_en(raw))

    row.update(feature_vals)
    # Persian price-in-words columns
    for num_col, word_col in PRICE_WORD_COLS.items():
        row[word_col] = price_words(row.get(num_col))
    row["_extras"] = extras
    return row


# --------------------------------------------------------------------------- #
# Sorting
# --------------------------------------------------------------------------- #
def sort_rows(rows, sort_arg, order):
    if not sort_arg:
        return rows
    cols = []
    for key in sort_arg.split(","):
        key = key.strip().lower()
        col = SORT_KEYS.get(key)
        if col:
            cols.append(col)
        else:
            print(f"  (ignoring unknown sort key '{key}')", file=sys.stderr)
    if not cols:
        return rows
    desc = (order == "desc")

    def keyfn(r):
        out = []
        for c in cols:
            v = r.get(c)
            if v is None:
                out.append((1, 0))                      # None always last
            elif isinstance(v, (int, float)):
                out.append((0, -v if desc else v))
            else:
                out.append((0, v))
        return out

    rows.sort(key=keyfn)
    return rows


# --------------------------------------------------------------------------- #
# Excel output
# --------------------------------------------------------------------------- #
def write_excel(rows, path):
    extra_keys = []
    for r in rows:
        for k in r.get("_extras", {}):
            if k not in extra_keys:
                extra_keys.append(k)

    headers = LEADING_COLS + extra_keys + TRAILING_COLS

    wb = Workbook()
    ws = wb.active
    ws.title = "Karaj Houses"
    ws.sheet_view.rightToLeft = True

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"

    for r in rows:
        merged = dict(r)
        merged.update(r.get("_extras", {}))
        ws.append([merged.get(h) for h in headers])

    # Interactive sort/filter dropdowns on every column.
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"

    for c, h in enumerate(headers, 1):
        width = 14
        if h in ("Title", "Description", "URL", "Total price (words)", "Price per m2 (words)"):
            width = 50
        elif h in ("Neighborhood", "Property type", "Floor", "Deed type",
                   "Heating", "Cooling", "Occupancy", "Hot water", "Facade"):
            width = 18
        ws.column_dimensions[get_column_letter(c)].width = width

    try:
        wb.save(path)
    except PermissionError:
        # Target is locked (usually open in Excel) — save to a timestamped fallback
        # instead of losing the whole scrape.
        import os
        base, ext = os.path.splitext(path)
        path = f"{base}_{datetime.now():%H%M%S}{ext}"
        wb.save(path)
        print(f"  (target was locked/open; saved to {path} instead)", file=sys.stderr)
    return headers, path


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser(description="Scrape house listings (apartments + residential villas) from Divar, for any Iranian city.")
    ap.add_argument("--city", default=None, help="city slug or Persian name (e.g. tehran, کرج). If omitted, you'll be prompted.")
    ap.add_argument("--max", type=int, default=500, help="max listings to collect (default 500)")
    ap.add_argument("--all", action="store_true", help="collect everything Divar will paginate")
    ap.add_argument("--sort", default="price", help="sort key(s), comma-separated: " + ", ".join(sorted(set(SORT_KEYS))))
    ap.add_argument("--order", choices=["asc", "desc"], default="desc", help="sort direction (default desc)")
    ap.add_argument("--out", default=None, help="output .xlsx path (default '<City> - <date>.xlsx')")
    args = ap.parse_args()

    if _fa_words is None:
        print("WARNING: num2fawords not installed; price-in-words columns will be blank.\n"
              "  Install with:  pip install num2fawords", file=sys.stderr)

    session = requests.Session()

    # 1) Which city?
    city = choose_city(session, args.city)
    city_id = str(city["id"])
    apply_zones = (city["slug"] == KARAJ_SLUG)

    # 2) How many? (prompt only in interactive mode)
    interactive = args.city is None
    if interactive:
        max_items = prompt_count()
    else:
        max_items = 10**9 if args.all else args.max

    out = args.out or f"{city['slug'].title()} - {datetime.now():%Y-%m-%d}.xlsx"

    print(f"\nCollecting up to {'ALL' if max_items >= 10**9 else max_items} houses in "
          f"{city['name']} (apartments + residential villas, excluding garden-villas & land)...")

    tokens = collect_tokens(session, city_id, max_items, apply_zones)
    print(f"Found {len(tokens)} listings after filtering. Fetching details...")

    rows = []
    for i, (token, web_info) in enumerate(tokens, 1):
        try:
            detail = fetch_detail(session, token)
            rows.append(parse_detail(detail, token, web_info))
        except Exception as e:
            print(f"  [{i}/{len(tokens)}] {token} FAILED: {e}", file=sys.stderr)
        if i % 25 == 0 or i == len(tokens):
            print(f"  {i}/{len(tokens)} done")
        time.sleep(REQUEST_PAUSE)

    if not rows:
        print("No listings collected.", file=sys.stderr)
        sys.exit(1)

    # Drop spam/placeholder prices (keep negotiable rows with no price).
    before = len(rows)
    rows = [r for r in rows
            if r.get("Total price (Toman)") is None
            or MIN_PRICE <= r["Total price (Toman)"] <= MAX_PRICE]
    if before != len(rows):
        print(f"Dropped {before - len(rows)} listings with spam/placeholder prices.")

    types = Counter(r.get("Property type") for r in rows)
    print("Mix:", dict(types))

    rows = sort_rows(rows, args.sort, args.order)
    headers, out = write_excel(rows, out)
    print(f"\nSaved {len(rows)} houses -> {out}  (sorted by {args.sort} {args.order})")
    print(f"Columns ({len(headers)}): {', '.join(headers)}")


if __name__ == "__main__":
    main()
