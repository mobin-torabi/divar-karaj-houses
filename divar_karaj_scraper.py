"""
Divar Karaj residential-for-sale scraper.

Collects house/apartment/villa/land sale listings in Karaj (city id 2) from
Divar's public API and writes one row per listing, with as many attributes as
Divar exposes, to an .xlsx file.

Usage:
    py -3 divar_karaj_scraper.py            # default: ~500 listings
    py -3 divar_karaj_scraper.py --max 100  # custom cap
    py -3 divar_karaj_scraper.py --all      # everything Divar will paginate
"""

import argparse
import json
import re
import sys
import time
from datetime import datetime

import requests

# Windows consoles default to cp1252; ensure Persian text prints cleanly.
try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------- #
# Config
# --------------------------------------------------------------------------- #
CITY_ID = "2"                       # Karaj
CATEGORY = "residential-sell"       # all residential for sale (apartment+villa+land)
LIST_URL = "https://api.divar.ir/v8/postlist/w/search"
DETAIL_URL = "https://api.divar.ir/v8/posts-v2/web/{token}"
POST_URL = "https://divar.ir/v/{token}"
HEADERS = {"User-Agent": "Mozilla/5.0", "Content-Type": "application/json"}
REQUEST_PAUSE = 1.0                 # seconds between requests (polite)
TIMEOUT = 30
RETRIES = 3
FEATURE_MODAL_TITLE = "ویژگی‌ها و امکانات"   # "Features & Amenities"

# Persian/Arabic digits -> ASCII
_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")

# Persian key/value spec title -> (english_header, kind). kind: int | price | rooms | text | floor
KNOWN_SPECS = {
    "متراژ": ("Area (m2)", "int"),
    "متراژ زمین": ("Land area (m2)", "int"),
    "ساخت": ("Year built", "int"),
    "اتاق": ("Rooms", "rooms"),
    "اتاق‌ها": ("Rooms", "rooms"),
    "قیمت کل": ("Total price (Toman)", "price"),
    "قیمت ملک": ("Total price (Toman)", "price"),       # land/garden listings
    "قیمت هر متر": ("Price per m2 (Toman)", "price"),
    "طبقه": ("Floor", "floor"),
    # --- modal "Features & Amenities" key/value rows ---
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

# FEATURE_ROW / GROUP_FEATURE_ROW carry a stable icon_name -> (header, persian_label_prefix)
# prefix None  => boolean feature (Yes/No, "... ندارد" means No)
# prefix set   => valued feature; value = title with the prefix stripped off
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

# Villa/land boolean features that arrive via FEATURE_ROW with a non-standard icon.
# Keyed by the base title (after stripping a trailing دارد/ندارد).
PERSIAN_FEATURE_MAP = {
    "حیاط": "Yard",
    "استخر": "Pool",
    "جکوزی": "Jacuzzi",
    "سونا": "Sauna",
    "وام": "Loan",
}

# Spec titles that are noise / not useful as columns
IGNORE_SPECS = {"تصویر ها برای همین ملک است؟"}

# Category slug -> clean English property type
PROPERTY_TYPES = {
    "apartment-sell": "Apartment",
    "house-villa-sell": "Villa / House",
    "plot-old": "Land / Old building",
    "residential-sell": "Residential",
}

# Column order for the final sheet (fixed leading columns)
LEADING_COLS = [
    "Title", "Neighborhood", "Property type",
    "Area (m2)", "Land area (m2)", "Year built", "Rooms",
    "Total price (Toman)", "Price per m2 (Toman)",
    "Floor", "Floor no", "Total floors", "Units per floor",
    "Elevator", "Parking", "Parking count", "Storage", "Balcony",
    "Bathroom", "Toilets count", "Bathrooms count",
    "Cooling", "Heating", "Hot water", "Floor material",
    "Kitchen", "Facade", "Orientation", "Deed type",
    "Occupancy", "Renovated", "Loan",
]
TRAILING_COLS = ["Description", "URL", "Token", "Scraped at"]
NEG_WORDS = ("ندارد", "نیست")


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
    s = re.sub(r"[‌‎‏‪-‮]", " ", s)   # strip RTL/LTR/joiner marks
    return re.sub(r"\s+", " ", s).strip()


def parse_floor(value):
    """'۳ از ۵' -> ('3 of 5', 3, 5)."""
    v = clean_text(fa_to_en(value or ""))
    nums = re.findall(r"\d+", v)
    floor_no = int(nums[0]) if len(nums) >= 1 else None
    total = int(nums[1]) if len(nums) >= 2 else None
    pretty = v.replace("از", "of") if v else None
    return pretty, floor_no, total


def yes_no(title):
    return "No" if any(clean_text(title).endswith(w) for w in NEG_WORDS) else "Yes"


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


def fetch_list_page(session, pagination_data=None):
    body = {
        "city_ids": [CITY_ID],
        "search_data": {"form_data": {"data": {"category": {"str": {"value": CATEGORY}}}}},
    }
    if pagination_data:
        body["pagination_data"] = pagination_data
    return _request(session, "POST", LIST_URL, headers=HEADERS, data=json.dumps(body)).json()


def iter_list_items(session, max_items):
    """Yield (token, web_info) up to max_items, paginating as needed."""
    pagination_data = None
    seen = set()
    while len(seen) < max_items:
        data = fetch_list_page(session, pagination_data)
        rows = [w for w in data.get("list_widgets", []) if w.get("widget_type") == "POST_ROW"]
        new = 0
        for w in rows:
            payload = w["data"].get("action", {}).get("payload", {})
            token = payload.get("token")
            if not token or token in seen:
                continue
            seen.add(token)
            new += 1
            yield token, payload.get("web_info", {})
            if len(seen) >= max_items:
                return
        pag = data.get("pagination", {})
        if not pag.get("has_next_page") or new == 0:
            return
        pagination_data = pag.get("data")
        time.sleep(REQUEST_PAUSE)


def fetch_detail(session, token):
    return _request(session, "GET", DETAIL_URL.format(token=token),
                    headers={"User-Agent": HEADERS["User-Agent"]}).json()


# --------------------------------------------------------------------------- #
# Detail parsing
# --------------------------------------------------------------------------- #
def find_feature_modal(obj):
    """Return the 'Features & Amenities' modal widget_list, searching anywhere."""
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
    specs = {}            # Persian title -> raw value (key/value rows)
    feature_vals = {}      # english header -> value/Yes/No (icon rows)
    extras = {}            # unmapped persian title -> value
    description = None
    property_type = None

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
                    for w in NEG_WORDS + ("دارد",):
                        if base.endswith(w):
                            base = base[: -len(w)].strip()
                    extras[PERSIAN_FEATURE_MAP.get(base, base)] = yes_no(title)

        elif wt == "DESCRIPTION_ROW":
            if description is None:      # first description row is the listing body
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
    row["_extras"] = extras
    return row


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

    for c, h in enumerate(headers, 1):
        width = 14
        if h in ("Title", "Description", "URL"):
            width = 50
        elif h in ("Neighborhood", "Property type", "Floor", "Deed type",
                   "Heating", "Cooling", "Occupancy", "Hot water", "Facade"):
            width = 18
        ws.column_dimensions[get_column_letter(c)].width = width

    wb.save(path)
    return headers


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser(description="Scrape Karaj residential-for-sale listings from Divar.")
    ap.add_argument("--max", type=int, default=500, help="max listings to collect (default 500)")
    ap.add_argument("--all", action="store_true", help="collect everything Divar will paginate")
    ap.add_argument("--out", default=None, help="output .xlsx path")
    args = ap.parse_args()

    max_items = 10**9 if args.all else args.max
    out = args.out or f"karaj_houses_{datetime.now():%Y-%m-%d}.xlsx"

    session = requests.Session()
    rows = []
    print(f"Collecting up to {'ALL' if args.all else max_items} Karaj listings...")

    tokens = list(iter_list_items(session, max_items))
    print(f"Found {len(tokens)} listings. Fetching details...")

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

    headers = write_excel(rows, out)
    print(f"\nSaved {len(rows)} listings -> {out}")
    print(f"Columns ({len(headers)}): {', '.join(headers)}")


if __name__ == "__main__":
    main()
