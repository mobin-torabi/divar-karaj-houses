"""
Divar house scraper (apartments + residential villa-houses), for any Iranian city.

Collects residential dwelling sale listings for a chosen city (optionally narrowed
to a district/area) from Divar's public API and writes one house per row to an .xlsx
in the Results/ folder, capturing as many attributes as Divar exposes. Garden-villas
(باغ‌ویلا) and bare land are excluded.

Usage:
    py -3 divar_scraper.py                                 # fully interactive
    py -3 divar_scraper.py --city tehran --max 200
    py -3 divar_scraper.py --city "غرب تهران" --filter "area 100-150, 2 rooms"
    py -3 divar_scraper.py --city karaj --all
    py -3 divar_scraper.py --city shiraz --sort area --order asc

Sort keys: price, ppm, area, year, rooms, type, neighborhood, floor
(You can also just open the .xlsx and use Excel's column filter arrows to
re-sort by any column interactively.)
"""

import argparse
import json
import os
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

# --- Right-to-left console rendering --------------------------------------- #
# The legacy Windows console (conhost, used by .bat) does not reorder RTL text, so
# Persian shows up reversed (تهران -> نارهت). Windows Terminal (sets WT_SESSION) does
# handle it. When the console can't, route output through arabic-reshaper +
# python-bidi so Persian reads correctly. Override with env DIVAR_BIDI=0 / 1.
_AR_RE = re.compile(r"[؀-ۿﭐ-﷿ﹰ-﻿]")


def _bidi_enabled():
    pref = os.environ.get("DIVAR_BIDI")
    if pref == "0":
        return False
    if pref == "1":
        return True
    return os.name == "nt" and not os.environ.get("WT_SESSION")


def _install_bidi_console():
    if not _bidi_enabled():
        return
    try:
        import arabic_reshaper
        from bidi.algorithm import get_display
    except Exception:
        return

    def fix(text):
        if not text or not _AR_RE.search(text):
            return text
        return "\n".join(
            get_display(arabic_reshaper.reshape(ln)) if ln and _AR_RE.search(ln) else ln
            for ln in text.split("\n"))

    class _BidiOut:
        def __init__(self, stream):
            self._s = stream

        def write(self, text):
            return self._s.write(fix(text))

        def flush(self):
            self._s.flush()

        def __getattr__(self, name):
            return getattr(self._s, name)

    sys.stdout = _BidiOut(sys.stdout)
    sys.stderr = _BidiOut(sys.stderr)


_install_bidi_console()


def ask(prompt=""):
    """input(), but route the prompt through our (possibly BiDi-fixing) stdout.

    CPython's input() writes its prompt to the raw fd, bypassing the wrapper, so we
    print the prompt ourselves first."""
    if prompt:
        sys.stdout.write(prompt)
        sys.stdout.flush()
    return input()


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

# --- Garden-villa exclusion (applied to house-villa listings, every city alike) - #
# Goal: keep apartments + detached/residential villa-houses (خانه ویلایی), and drop
# anything garden/orchard/recreational (باغ‌ویلا) as aggressively as possible.
# Divar has no structured field for this, so we read title/neighborhood signals.
# Everything here is universal — there is NO city-specific logic anywhere.
GARDEN_KEYWORDS = ["باغویلا", "ویلاباغ", "باغچه", "خانهباغ", "خونهباغ",
                   "ویلاجنگلی", "باغجنگلی", "خانهجنگلی", "جنگلی", "ویوجنگل",
                   "مشجر", "ییلاقی", "ییلاق", "تفریحی", "کشاورزی", "ویلاییباغ",
                   "باغویلایی", "زمینکشاورزی", "باغمشجر"]
GARDEN_BARE = re.compile(r"باغ[0-9۰-۹]")   # e.g. "باغ ۵۰۰۰ متری" (an orchard, not a house)
# A standalone "باغ" word (e.g. "فروش باغ", "باغ ویلا") almost always means a garden —
# but several legitimate residential neighborhoods contain "باغ"; don't drop those.
GARDEN_WORD = re.compile(r"(?:^|[\s‌])باغ(?:[\s‌]|$|[0-9۰-۹])")
BAGH_EXEMPT = ["باغستان", "باغفردوس", "باغفیض", "چهارباغ", "باغ ملک", "باغملک"]

# Interactive "how many?" menu options. 500 is the maximum.
MAX_LISTINGS = 500
COUNT_OPTIONS = [10, 50, 200, 500]

# All result spreadsheets go in a "Results" folder next to this script.
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RESULTS_DIR = os.path.join(BASE_DIR, "Results")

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


def is_garden_villa(title, district):
    """True if a house-villa listing looks like a garden-villa / orchard (to exclude).

    Purely content-based (title + neighborhood text); applied identically for every
    city. No city-specific rules."""
    raw = f"{title or ''} {district or ''}"
    t = _norm(title) + "|" + _norm(district)
    if any(kw in t for kw in GARDEN_KEYWORDS):
        return True
    if GARDEN_BARE.search(t):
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


def fetch_list_page(session, city_id, category, district_ids=None, pagination_data=None):
    data = {"category": {"str": {"value": category}}}
    if district_ids:
        data["districts"] = {"repeated_string": {"value": [str(d) for d in district_ids]}}
    body = {"city_ids": [str(city_id)], "search_data": {"form_data": {"data": data}}}
    if pagination_data:
        body["pagination_data"] = pagination_data
    return _request(session, "POST", LIST_URL, headers=HEADERS, data=json.dumps(body)).json()


def collect_tokens(session, city_id, max_items, district_ids=None):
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
            data = fetch_list_page(session, city_id, category, district_ids, s["cursor"])
            rows = [w for w in data.get("list_widgets", []) if w.get("widget_type") == "POST_ROW"]
            for w in rows:
                payload = w["data"].get("action", {}).get("payload", {})
                token = payload.get("token")
                if not token or token in seen:
                    continue
                wi = payload.get("web_info", {})
                if category != APARTMENT_CATEGORY and is_garden_villa(
                        wi.get("title", ""), wi.get("district_persian", "")):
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
        raw = ask(f"Choose 1-{len(COUNT_OPTIONS)} [default {len(COUNT_OPTIONS)}]: ").strip().strip("﻿​")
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
                query = ask("\nEnter the city (English slug or Persian name, "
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
        sel = ask("  Pick a number (or type a more specific name): ").strip()
        if sel.isdigit() and 1 <= int(sel) <= len(matches):
            c = matches[int(sel) - 1]
            print(f"  -> {c['name']} ({c['slug']})")
            return c
        query = sel or None


# --------------------------------------------------------------------------- #
# District (neighborhood) selection within a city
# --------------------------------------------------------------------------- #
DISTRICTS_URL = "https://api.divar.ir/v8/places/cities/{city_id}/districts"
EN_DIRECTION = {"west": "غرب", "east": "شرق", "north": "شمال", "south": "جنوب",
                "central": "مرکز", "center": "مرکز", "centre": "مرکز"}


def fetch_districts(session, city_id):
    j = _request(session, "GET", DISTRICTS_URL.format(city_id=city_id),
                 headers={"User-Agent": HEADERS["User-Agent"]}).json()
    return j.get("districts", [])


def _translate_terms(text):
    """Map English direction words to Persian so they match Persian district names."""
    out = text or ""
    for en, fa in EN_DIRECTION.items():
        out = re.sub(rf"\b{en}\b", fa, out, flags=re.IGNORECASE)
    return out


def match_districts(query, districts):
    q = _translate_terms(query).strip().lower()
    qn = _norm(_translate_terms(query))
    if not qn:
        return []
    exact = [d for d in districts
             if d.get("slug", "").lower() == q or _norm(d.get("name", "")) == qn]
    if exact:
        return exact
    return [d for d in districts
            if (qn and qn in _norm(d.get("name", ""))) or q in d.get("slug", "").lower()]


def find_city_in_text(text, cities):
    """Detect a city mentioned anywhere in `text`. Return (city, remainder_text)."""
    translated = _translate_terms(text)
    tn = _norm(translated)
    tl = translated.lower()
    best, best_len, kind = None, 0, None
    for c in cities:
        name_n = _norm(c.get("name", ""))
        if name_n and name_n in tn and len(name_n) > best_len:
            best, best_len, kind = c, len(name_n), "name"
    if not best:
        for c in cities:
            slug = c.get("slug", "").lower()
            if slug and re.search(rf"(^|[\s\-]){re.escape(slug)}($|[\s\-])", tl) and len(slug) > best_len:
                best, best_len, kind = c, len(slug), "slug"
    if not best:
        return None, text
    drop = best["name"] if kind == "name" else best["slug"]
    # remove only the whole-word city mention (so "tehran" doesn't get cut out of "tehranpars")
    remainder = re.sub(rf"(^|[\s\-]){re.escape(drop)}($|[\s\-])", " ", translated,
                       flags=re.IGNORECASE).strip(" -،,")
    return best, remainder


def _pick_districts(matches, district_query):
    """Given >1 matching districts, let the user choose one / several / all."""
    matches = matches[:25]
    print(f"  Found {len(matches)} areas matching '{district_query}':")
    for i, d in enumerate(matches, 1):
        print(f"    {i:>2}. {d['name']}")
    print("     a. ALL of the above")
    sel = ask("  Pick number(s) (e.g. 1 or 1,3) or 'a' for all [a]: ").strip().lower()
    if sel in ("", "a", "all"):
        return matches
    chosen = []
    for part in re.split(r"[,\s]+", sel):
        if part.isdigit() and 1 <= int(part) <= len(matches):
            chosen.append(matches[int(part) - 1])
    return chosen or matches


# Direction words -> canonical key. A direction means the GEOGRAPHIC part of the city
# (or of a named area), computed from district centroids — NOT districts whose name
# happens to contain the word. So "Tehran west" = the western third of Tehran.
DIR_WORDS = {
    "west": "west", "غرب": "west", "غربی": "west",
    "east": "east", "شرق": "east", "شرقی": "east",
    "north": "north", "شمال": "north", "شمالی": "north",
    "south": "south", "جنوب": "south", "جنوبی": "south",
    "center": "central", "central": "central", "centre": "central",
    "مرکز": "central", "مرکزی": "central",
}
DIR_FRACTION = 0.30   # a "direction" keeps roughly this share of the area, by centroid
# Persian directional suffix used in district names (تهرانپارس غربی = "Tehranpars west").
PERSIAN_DIR_SUFFIX = {"west": "غرب", "east": "شرق", "north": "شمال", "south": "جنوب", "central": "مرکز"}


def extract_direction(text):
    """Pull a direction word out of `text`. Return (direction|None, rest_text)."""
    toks = [tk for tk in re.split(r"[\s‌_\-]+", (text or "").strip()) if tk]
    direction, rest = None, []
    for tk in toks:
        key = DIR_WORDS.get(tk.lower())
        if key and direction is None:
            direction = key
        else:
            rest.append(tk)
    return direction, " ".join(rest).strip()


def apply_direction(districts, direction, fraction=DIR_FRACTION):
    """Keep the districts that lie in `direction` (by centroid lat/long)."""
    pts = [(d, d.get("centroid", {}).get("latitude"), d.get("centroid", {}).get("longitude"))
           for d in districts]
    pts = [(d, la, lo) for d, la, lo in pts
           if isinstance(la, (int, float)) and isinstance(lo, (int, float)) and (la or lo)]
    if not pts:
        return districts
    if direction == "west":
        pts.sort(key=lambda x: x[2])
    elif direction == "east":
        pts.sort(key=lambda x: -x[2])
    elif direction == "north":
        pts.sort(key=lambda x: -x[1])
    elif direction == "south":
        pts.sort(key=lambda x: x[1])
    else:  # central
        clat = sum(p[1] for p in pts) / len(pts)
        clon = sum(p[2] for p in pts) / len(pts)
        pts.sort(key=lambda x: (x[1] - clat) ** 2 + (x[2] - clon) ** 2)
    k = max(1, round(len(pts) * fraction))
    return [d for d, _, _ in pts[:k]]


def exact_districts(query, districts):
    """Districts whose name/slug exactly equals the query (a proper name, e.g. شهرک غرب)."""
    q = (query or "").strip().lower()
    qn = _norm(query)
    return [d for d in districts if _norm(d.get("name", "")) == qn or d.get("slug", "").lower() == q]


def _announce(chosen, where):
    names = ", ".join(d["name"] for d in chosen[:8])
    more = f" … (+{len(chosen) - 8} more)" if len(chosen) > 8 else ""
    print(f"  Selected {len(chosen)} area(s) in the {where}: {names}{more}")


def resolve_location(session, query):
    """Resolve a free-form location string into (city, district_ids, label).

    Works the same for every city. Understands, in either language/order:
      'tehran', 'تهران'                      -> whole city
      'karaj gohardasht', 'کرج گوهردشت'      -> a named area
      'tehran west', 'غرب تهران'             -> the GEOGRAPHIC west of the city
      'west tehranpars tehran'               -> the west of a named area
      'fardis'                               -> its own city on Divar
    """
    cities = fetch_cities(session)
    interactive = query is None
    city, remainder = None, ""

    while city is None:
        if not query:
            try:
                query = ask("\nWhere? (city, optionally an area and/or a direction — e.g.  "
                              "tehran  /  غرب تهران  /  karaj gohardasht ): ")
            except EOFError:
                print("No location provided.", file=sys.stderr)
                sys.exit(1)
        query = query.strip().strip("﻿​‎‏").strip()
        city, remainder = find_city_in_text(query, cities)
        if city is None:
            cand = match_cities(query, cities)
            if len(cand) == 1:
                city, remainder = cand[0], ""
            elif len(cand) > 1:
                cand = cand[:20]
                print(f"  Multiple cities match '{query}':")
                for i, c in enumerate(cand, 1):
                    print(f"    {i:>2}. {c['name']}  ({c['slug']})")
                sel = ask("  Pick a number: ").strip()
                if sel.isdigit() and 1 <= int(sel) <= len(cand):
                    city, remainder = cand[int(sel) - 1], ""
            if city is None:
                print(f"  No city found for '{query}'. Try e.g. tehran, karaj, mashhad, isfahan.")
                query = None
    print(f"  City: {city['name']} ({city['slug']})")

    area_text = remainder
    if interactive and not area_text:
        area_text = ask(f"  Narrow within {city['name']}? (Enter = whole city, or an area "
                          f"and/or direction — e.g. 'گوهردشت', 'north', 'west tehranpars'): "
                          ).strip().strip("﻿​‎‏")
    if not area_text:
        return city, None, None

    districts = fetch_districts(session, city["id"])
    direction, rest = extract_direction(area_text)

    # A) pure direction -> geographic part of the whole city
    if direction and not rest:
        chosen = apply_direction(districts, direction)
        _announce(chosen, f"{direction} of {city['name']}")
        return city, [d["id"] for d in chosen], direction

    # B) direction + name -> prefer a proper directional district name (تهرانپارس غربی =
    #    "Tehranpars west"); else the geographic side of that named area; else whole-city geo.
    if direction and rest:
        exact = exact_districts(area_text, districts)
        if exact:
            print(f"  Area: {exact[0]['name']}")
            return city, [d["id"] for d in exact], exact[0]["name"]
        base = match_districts(rest, districts)
        if base:
            suffix = PERSIAN_DIR_SUFFIX[direction]
            named_dir = [d for d in base if suffix in _norm(d["name"])]
            if named_dir:
                print(f"  Area: {', '.join(d['name'] for d in named_dir)}")
                return city, [d["id"] for d in named_dir], named_dir[0]["name"]
            chosen = apply_direction(base, direction)
        else:
            chosen = apply_direction(districts, direction)
        _announce(chosen, f"{direction} of {rest}")
        return city, [d["id"] for d in chosen], f"{rest} {direction}"

    # C) no direction -> match by name (interactive pick if several)
    while True:
        matches = match_districts(area_text, districts)
        if matches:
            if len(matches) == 1:
                d = matches[0]
                print(f"  Area: {d['name']}")
                return city, [d["id"]], d["name"]
            chosen = _pick_districts(matches, area_text) if interactive else matches
            print(f"  Areas: {', '.join(d['name'] for d in chosen)}")
            return city, [d["id"] for d in chosen], (chosen[0]["name"] if len(chosen) == 1 else area_text)
        print(f"  No area matching '{area_text}' in {city['name']}.")
        if not interactive:
            return city, None, None
        area_text = ask("  Try another area, or press Enter for the whole city: ").strip().strip("﻿​‎‏")
        if not area_text:
            return city, None, None


# --------------------------------------------------------------------------- #
# Optional free-form search filters (price / area / rooms / year / amenities)
# --------------------------------------------------------------------------- #
def _to_toman(value, unit_hint):
    if "میلیارد" in unit_hint or "billion" in unit_hint:
        return value * 1_000_000_000
    if "میلیون" in unit_hint or "million" in unit_hint:
        return value * 1_000_000
    if value < 10_000:          # bare small number with no unit -> assume billions
        return value * 1_000_000_000
    return value


_LO_WORDS = ["over", "above", "more", "at least", "min", "from", "after", "newer", "least",
             "بالای", "بیش", "حداقل", "بزرگتر", "بعد", "از بالا"]
_HI_WORDS = ["under", "below", "less", "max", "up to", "most", "before", "older", "maximum",
             "زیر", "کمتر", "حداکثر", "کوچکتر", "پایین", "قبل", "تا"]
# Persian word-numbers, converted only when they sit right before a room word.
_PWN = {"یک": "1", "دو": "2", "سه": "3", "چهار": "4", "پنج": "5", "شش": "6"}
_EWN = {"one": "1", "two": "2", "three": "3", "four": "4", "five": "5", "six": "6"}


def _constraint(clause):
    """Parse a clause into (lo, hi). Understands ranges and comparators."""
    nums = [float(n) for n in re.findall(r"\d+(?:\.\d+)?", clause)]
    if not nums:
        return None, None
    if len(nums) >= 2 and ("between" in clause or "بین" in clause or " to " in clause
                           or " تا " in clause or "-" in clause or "–" in clause):
        return min(nums[0], nums[1]), max(nums[0], nums[1])
    n = nums[0]
    if any(w in clause for w in _HI_WORDS):
        return None, n
    if any(w in clause for w in _LO_WORDS):
        return n, None
    return n, n


def _preprocess_filter(text):
    t = fa_to_en(text).lower().replace("متری", "متر").replace("m²", "m2")
    for w, d in _PWN.items():
        t = re.sub(rf"(?<![‌؀-ۿ]){w}(?=[\s‌]*(?:خواب|اتاق))", d, t)
    for w, d in _EWN.items():
        t = re.sub(rf"\b{w}\b(?=\s*(?:room|bed))", d, t)
    return t


def parse_filters(text):
    """Turn a free-form description into (descriptions, predicates).

    Understands, in English or Persian, comma-separated constraints such as:
      'price under 5 billion', 'بین ۳ تا ۵ میلیارد', 'area between 100 and 150 m2',
      'بالای ۱۲۰ متر', '2 rooms', 'سه خوابه', 'built after 1400', 'نوساز',
      'with parking', 'با آسانسور', 'no elevator'."""
    if not text or not text.strip():
        return [], []
    full = _preprocess_filter(text)
    full = re.sub(r"(\d)\s+and\s+(\d)", r"\1 to \2", full)   # keep "between X and Y" intact
    clauses = [c for c in re.split(r"[,،؛;\n]+| and ", full) if c.strip()]
    descs, preds, seen = [], [], set()

    def has(c, kws):
        return any(k in c for k in kws)

    for clause in clauses:
        c = " " + clause.strip() + " "

        if "price" not in seen and has(c, ["میلیارد", "میلیون", "تومان", "price", "قیمت", "بودجه", "budget"]):
            lo, hi = _constraint(c)
            if lo is not None or hi is not None:
                lo_t = _to_toman(lo, c) if lo is not None else None
                hi_t = _to_toman(hi, c) if hi is not None else None
                seen.add("price")
                descs.append("price " + (f"{lo_t:,.0f}–{hi_t:,.0f}" if lo_t and hi_t else
                                         f"≤ {hi_t:,.0f}" if hi_t else f"≥ {lo_t:,.0f}") + " Toman")
                preds.append(lambda r, lo=lo_t, hi=hi_t: _num_ok(r.get("Total price (Toman)"), lo, hi))

        if "area" not in seen and has(c, ["m2", "متر", "متراژ", "meter", "area", "sqm"]):
            lo, hi = _constraint(c)
            if lo is not None or hi is not None:
                seen.add("area")
                descs.append("area " + (f"{lo:g}–{hi:g} m²" if lo and hi else
                                        f"≤ {hi:g} m²" if hi else f"≥ {lo:g} m²"))
                preds.append(lambda r, lo=lo, hi=hi: _num_ok(r.get("Area (m2)"), lo, hi))

        if "rooms" not in seen and has(c, ["room", "bed", "خواب", "اتاق"]):
            lo, hi = _constraint(c)
            if lo is not None or hi is not None:
                seen.add("rooms")
                descs.append("rooms " + (f"{lo:g}–{hi:g}" if lo and hi and lo != hi else f"{(hi or lo):g}"))
                preds.append(lambda r, lo=lo, hi=hi: _num_ok(_room_int(r.get("Rooms")), lo, hi))

        if "year" not in seen and ("نوساز" in c or "newly built" in c or "new build" in c):
            seen.add("year")
            descs.append("built ≥ 1400 (نوساز)")
            preds.append(lambda r: _num_ok(r.get("Year built"), 1400, None))
        elif "year" not in seen and has(c, ["ساخت", "سال", "year", "built", "newer", "age"]):
            lo, hi = _constraint(c)
            if lo is not None or hi is not None:
                seen.add("year")
                descs.append("year " + (f"{lo:g}–{hi:g}" if lo and hi else
                                        f"≤ {hi:g}" if hi else f"≥ {lo:g}"))
                preds.append(lambda r, lo=lo, hi=hi: _num_ok(r.get("Year built"), lo, hi))

        if "elev" not in seen and ("آسانسور" in c or "elevator" in c):
            want = not (("no " in c and "elevator" in c) or "بدون آسانسور" in c or "آسانسور ندار" in c)
            seen.add("elev")
            descs.append(("with" if want else "no") + " elevator")
            preds.append(lambda r, want=want: (r.get("Elevator") == "Yes") == want)

        if "park" not in seen and ("پارکینگ" in c or "parking" in c):
            want = not (("no " in c and "parking" in c) or "بدون پارکینگ" in c or "پارکینگ ندار" in c)
            seen.add("park")
            descs.append(("with" if want else "no") + " parking")
            preds.append(lambda r, want=want: (r.get("Parking") == "Yes") == want)

    return descs, preds


def _num_ok(value, lo, hi):
    if value is None:
        return False
    if lo is not None and value < lo:
        return False
    if hi is not None and value > hi:
        return False
    return True


def _room_int(rooms):
    if rooms is None:
        return None
    digits = re.sub(r"\D", "", fa_to_en(str(rooms)))
    if digits:
        return int(digits)
    return 0 if ("بدون" in str(rooms) or "studio" in str(rooms).lower()) else None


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
    ws.title = "Houses"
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
def _safe_filename(s):
    return re.sub(r'[\\/:*?"<>|]+', " ", s).strip()


def main():
    ap = argparse.ArgumentParser(description="Scrape house listings (apartments + residential villas) from Divar, for any Iranian city/area.")
    ap.add_argument("--city", default=None, help="location: city, or 'area city' (e.g. tehran, 'غرب تهران'). If omitted, you'll be prompted.")
    ap.add_argument("--filter", default=None, help="free-form filters, e.g. 'price under 5 billion, area 100-150, 2 rooms'")
    ap.add_argument("--max", type=int, default=500, help="max listings to collect (default 500)")
    ap.add_argument("--all", action="store_true", help="collect everything Divar will paginate")
    ap.add_argument("--sort", default="price", help="sort key(s), comma-separated: " + ", ".join(sorted(set(SORT_KEYS))))
    ap.add_argument("--order", choices=["asc", "desc"], default="desc", help="sort direction (default desc)")
    ap.add_argument("--out", default=None, help="output .xlsx path (default 'Results/<City>[ - <area>] - <date>.xlsx')")
    args = ap.parse_args()

    if _fa_words is None:
        print("WARNING: num2fawords not installed; price-in-words columns will be blank.\n"
              "  Install with:  pip install num2fawords", file=sys.stderr)

    session = requests.Session()
    interactive = args.city is None

    # 1) Where? (city + optional district)
    city, district_ids, area_label = resolve_location(session, args.city)
    city_id = str(city["id"])

    # 2) How many?
    max_items = prompt_count() if interactive else (10**9 if args.all else args.max)

    # 3) Optional free-form filters
    filter_text = args.filter
    if interactive and filter_text is None:
        filter_text = ask("\nAny filters? (e.g. 'price under 5 billion, area 100-150 m2, "
                            "2 rooms, با پارکینگ' — or Enter to skip): ").strip().strip("﻿​‎‏")
    descs, preds = parse_filters(filter_text or "")
    if filter_text and not descs:
        print("  (couldn't parse any filters from that — continuing without them)")
    elif descs:
        print("  Filters understood: " + "; ".join(descs))

    where = city["name"] + (f" / {area_label}" if area_label else "")
    print(f"\nCollecting up to {'ALL' if max_items >= 10**9 else max_items} houses in "
          f"{where} (apartments + residential villas, excluding garden-villas & land)...")

    tokens = collect_tokens(session, city_id, max_items, district_ids)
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

    # Apply user filters
    if preds:
        before = len(rows)
        rows = [r for r in rows if all(p(r) for p in preds)]
        print(f"Filters matched {len(rows)} of {before} listings.")
        if not rows:
            print("No listings matched your filters — try loosening them.", file=sys.stderr)
            sys.exit(1)

    print("Mix:", dict(Counter(r.get("Property type") for r in rows)))

    rows = sort_rows(rows, args.sort, args.order)

    if args.out:
        out = args.out
    else:
        name = _safe_filename(city["slug"].title() + (f" - {area_label}" if area_label else ""))
        os.makedirs(RESULTS_DIR, exist_ok=True)
        out = os.path.join(RESULTS_DIR, f"{name} - {datetime.now():%Y-%m-%d}.xlsx")

    headers, out = write_excel(rows, out)
    print(f"\nSaved {len(rows)} houses -> {out}  (sorted by {args.sort} {args.order})")
    print(f"Columns ({len(headers)}): {', '.join(headers)}")


if __name__ == "__main__":
    main()
