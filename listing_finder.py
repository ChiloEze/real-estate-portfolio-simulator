#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
listing_finder.py - find for-sale houses near a college campus and score each one with plan_model.py, or search
for a home of your own anywhere (search).

It only uses sources that allow automated use, or files you export yourself:
  rentcast  RentCast's listings API (free key: 50 requests a month, then about $0.20 each)
  redfin    the CSV from Redfin's "Download All" link on a search you ran yourself
  text      plain text you pasted from listing pages (separate listings with a line of ---)
It does not scrape Zillow, Homes.com, Realtor.com or Redfin pages; their terms prohibit it.

What it looks up for you:
  - local rents: RentCast rental listings near campus, fitted to rent per room by distance and bedrooms
    (rent_fit.json, refreshed when it's over 30 days old; 2 requests)
  - for the best houses (--lookup N): the county assessment and last tax bill, and RentCast's rent estimate for that
    house (2 requests per house)
  - each house's town, from the U.S. Census Bureau's free geocoder, for its FY property tax rate
  - this week's mortgage rate, from Freddie Mac's weekly survey (through plan_model.py)

Put this file and plan_model.py in the same folder. Standard library only (Python 3.8+).

The simple way: pick a year from your plan's table. The year picks the method (rooms to students in 2027, sober homes
from 2028), the method picks the fit curve, and the curve sets the price cap. It prints only the houses that fit.
  py listing_finder.py find --year 2027                         # house #1: rooms to students near UMD
  py listing_finder.py find --year 2029                         # a sober home, 8 miles around UMD
  py listing_finder.py find --year 2036 --method flip           # flips (your plan flips 2031-2050)
  py listing_finder.py find --year 2033 --campus region         # near colleges across the region
  add --method student|sober|family|flip to judge houses another way, --show all to see houses that don't fit,
  --repairs-pct 25 for a flip's repairs, and any search option below (--radius, --max-price, --built-after 1990, --lookup ...)

A home for yourself (no plan, no curve): your own filters near any place, 1 point a search.
  py listing_finder.py search --max-price 450000 --min-beds 3 --max-beds 4          # near Owings Mills, MD
  py listing_finder.py search --near "Towson, MD" --radius 3 --max-price 400000 --min-baths 2 --built-after 1990
  py listing_finder.py search --from-cache cache\\rentcast_owings_mills_2027-01-15_ab12cd.json --sort price   # free
  Each house gets its monthly cost (--down 5 by default, --fha, --down 100 for cash), and a resale rating against
  similar homes nearby (same type, +/-1 bedroom, similar size and age): GOOD = priced 5-30% under them, FAIR = within 5%,
  WEAK = 5%+ over, CHECK = 30%+ under (likely needs work). The resale numbers use your plan's 3% a year price
  growth, its mortgage rate and the flips' 8% selling costs. Sort with --sort resale|price|newest|size|distance.
  Files: homes_<place>_<date>.csv and .txt (separate from found_*, so assign_house.py never picks them up).

Windows PowerShell:
  $env:RENTCAST_API_KEY = "paste-your-key"          # once per PowerShell window
  py listing_finder.py rentcast --campus umd --radius 3 --max-price 450000 --lookup 5
  py listing_finder.py rents --campus umd --radius 3                           # refit local rents now
  py listing_finder.py redfin "$HOME\\Downloads\\redfin_2026-12-13.csv" --campus umd --radius 3
  py listing_finder.py text pasted.txt --campus umd
  py listing_finder.py campus "Towson University, Towson, MD" --alias towson   # add another campus
  py listing_finder.py campuses                                                # colleges within 200 mi of Baltimore County
  py listing_finder.py rentcast --campus region --max-price 300000 --lookup 0  # search near all of them at once
  py listing_finder.py usage                                                   # points left, and what each command costs
  py listing_finder.py usage --reset-day 5 --set-used 43                       # match RentCast's dashboard (your numbers)

Anything that uses RentCast points (requests) first shows how many you have left and what it will cost,
then asks y/N. Add --yes to skip the question.

Region search (--campus region): campuses come from the U.S. Dept. of Education's IPEDS directory (4-year public
and nonprofit, 5,000+ students, in MD, DC, DE, PA, VA and WV, within 200 miles of Towson, Baltimore County's seat).
Nearby campuses share one search area; each area costs 1 point, plus 2 the first time its rents are needed.
Outside Prince George's County, property tax starts from a published rate (county where known, else the state
average) and each house is scored with the tenant limit in occupancy_caps.json (4 unrelated when the town isn't
listed there); --lookup replaces the tax with the county record.

Every search writes two files next to this script (or to --out):
  found_<campus>_<date>.csv  one row per house: the columns plan_model.py reads, plus the fit
  found_<campus>_<date>.txt  the same houses as plain text, best first (paste or attach this for Claude)

Options shared with plan_model.py: --rates falling|flat|rising|old, --config my.json, --set key=value, --no-live
"""
import argparse
import calendar
import csv
import datetime as dt
import hashlib
import json
import math
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
try:
    import plan_model as PM
except ImportError:  # still useful without it: the files just won't have a fit
    PM = None

try:
    sys.stdout.reconfigure(errors="replace")
except (AttributeError, ValueError):
    pass

RENTCAST_BASE = "https://api.rentcast.io/v1"
CENSUS_GEO = "https://geocoding.geo.census.gov/geocoder/geographies"
NOMINATIM_URL = "https://nominatim.openstreetmap.org/search"
FREE_CALLS_PER_MONTH = 50
OVERAGE_PER_CALL = 0.20
DEFAULT_CALL_CAP = 100           # a guard against runaway use: at most about $10 a month past the free 50
RENT_FIT_MAX_AGE = 30            # days

# Property tax outside Prince George's County, percent of value. Statewide numbers are published effective rates on
# owner-occupied homes (2024 data, Tax Foundation and others); rentals often pay more, so they're flagged as rough
# and --lookup's county record replaces them.
STATE_TAX = {"MD": 0.97, "DC": 0.85, "DE": 0.50, "PA": 1.26, "VA": 0.81, "WV": 0.53}
COUNTY_TAX = [   # (state, text in RentCast's county name, percent, where it comes from); first match wins
    ("MD", "baltimore city", 2.360, "Baltimore City rate 2.248 + state 0.112 per $100"),
    ("MD", "baltimore", 1.212, "Baltimore County rate 1.100 + state 0.112 per $100"),
    ("PA", "philadelphia", 1.3998, "Philadelphia rate 1.3998%"),
    ("DC", "district of columbia", 0.85, "DC residential rate 0.85 per $100 (no homestead deduction on a rental)"),
]
STATE_FIPS = {"24": "MD", "11": "DC", "10": "DE", "42": "PA", "51": "VA", "54": "WV", "34": "NJ", "36": "NY",
              "37": "NC", "39": "OH"}
CAPS_FILE = "occupancy_caps.json"
CAPS_DEFAULT = {"default": 4, "MD:Prince George's": 5}

CAMPUSES = {
    # center of campus: Adele H. Stamp Student Union
    "umd": {"name": "University of Maryland, College Park", "lat": 38.9880, "lon": -76.9450},
}

VERDICT_ORDER = {"STRONG FIT": 0, "FIT (minimum)": 1, "BREAK-EVEN ONLY": 2, "NO FIT": 3, "NOT SCORED": 4}


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------
class FetchError(Exception):
    pass


class BudgetError(Exception):
    pass


def data_path(name):
    return os.path.join(HERE, name)


def load_json(path, default):
    try:
        with open(path, encoding="utf-8") as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return default


def save_json(path, obj):
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, indent=1)


class RetryableError(FetchError):
    """Worth one more try: a timeout, a dropped connection, a busy server or a cut-off answer."""


def http_get_json(url, headers=None, timeout=30):
    req = urllib.request.Request(url, headers={"Accept": "application/json", **(headers or {})})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            raw = r.read()
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", "replace")[:300]
        kind = RetryableError if e.code == 429 or e.code >= 500 else FetchError
        raise kind(f"HTTP {e.code}: {body}") from None
    except urllib.error.URLError as e:
        raise RetryableError(f"network error: {e.reason}") from None
    except TimeoutError:
        raise RetryableError(f"no answer within {timeout} seconds") from None
    except OSError as e:
        raise RetryableError(f"the connection dropped ({e})") from None
    try:
        return json.loads(raw.decode("utf-8"))
    except ValueError:
        start = raw[:120].decode("utf-8", "replace").strip().replace("\n", " ")
        raise RetryableError(f"the answer wasn't readable data ({len(raw):,} bytes, starting: {start!r})") from None


def miles_between(lat1, lon1, lat2, lon2):
    r = 3958.8
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp, dl = math.radians(lat2 - lat1), math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("$", "").replace(",", "").strip()
    if not s or s.lower() in ("n/a", "na", "none", "-", "—"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def norm_type(t):
    s = (t or "").lower()
    if "single" in s:
        return "Single Family"
    if "town" in s:
        return "Townhouse"
    if "condo" in s or "co-op" in s or "coop" in s:
        return "Condo"
    if "multi" in s or "duplex" in s or "triplex" in s or "2-4" in s:
        return "Multi-Family"
    if "manufactured" in s or "mobile" in s:
        return "Manufactured"
    if "land" in s or s.strip() == "lot":
        return "Land"
    return (t or "").strip()


def addr_key(a):
    return re.sub(r"[^a-z0-9]", "", (a or "").lower())


def stamp():
    return dt.date.today().isoformat()


def percentile(xs, p):
    xs = sorted(xs)
    if not xs:
        return 0.0
    k = (len(xs) - 1) * p
    f = math.floor(k)
    c = min(f + 1, len(xs) - 1)
    return xs[f] + (xs[c] - xs[f]) * (k - f)


# ---------------------------------------------------------------------------
# Campus lookup
# ---------------------------------------------------------------------------
def get_campus(text, contact=None):
    key = text.strip().lower()
    if key in CAMPUSES:
        return {"key": key, **CAMPUSES[key]}
    saved = load_json(data_path("campuses.json"), {})
    if key in saved:
        return {"key": key, **saved[key]}
    m = re.match(r"^\s*(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)\s*$", text)
    if m:
        lat, lon = float(m.group(1)), float(m.group(2))
        return {"key": f"pt{lat:.3f}_{lon:.3f}".replace("-", "m"), "name": f"point {lat:.4f}, {lon:.4f}",
                "lat": lat, "lon": lon}
    found = lookup_campus(text, contact)
    alias = re.sub(r"[^a-z0-9]+", "_", key).strip("_")[:30]
    saved[alias] = found
    save_json(data_path("campuses.json"), saved)
    return {"key": alias, **found}


def lookup_campus(query, contact=None):
    """One lookup on OpenStreetMap's Nominatim (allowed for light use; results are cached)."""
    ua = "listing_finder.py/1.0 (personal real estate planning" + (f"; {contact}" if contact else "") + ")"
    url = NOMINATIM_URL + "?" + urllib.parse.urlencode(
        {"q": query, "format": "jsonv2", "limit": 1, "countrycodes": "us"})
    data = http_get_json(url, {"User-Agent": ua})
    time.sleep(1.1)  # Nominatim allows at most one request per second
    if not data:
        raise LookupError(f"OpenStreetMap found nothing for '{query}'. Try a fuller name or 'lat,lon'.")
    d = data[0]
    print("Location from OpenStreetMap (Nominatim), (c) OpenStreetMap contributors, ODbL.")
    return {"name": d.get("display_name", query)[:120], "lat": float(d["lat"]), "lon": float(d["lon"])}


# ---------------------------------------------------------------------------
# Where each house is: coordinates and town (U.S. Census Bureau geocoder, free public service)
# ---------------------------------------------------------------------------
def census_lookup(lat, lon, address, cache, need_county=False):
    """(lat, lon, town, county) for a house; town is 'Unincorporated' outside every incorporated place, and county is
    {"name", "state", "fips"} or None. Uses coordinates when known, else the address. Network trouble isn't cached,
    so it retries next run."""
    key = f"geo:{lat:.5f},{lon:.5f}" if lat is not None and lon is not None else "geo:" + addr_key(address)
    hit = cache.get(key)
    if hit and (len(hit) > 3 or not need_county):
        return tuple(hit) if len(hit) > 3 else (*hit, None)
    params = {"benchmark": "Public_AR_Current", "vintage": "Current_Current", "layers": "all", "format": "json"}
    if lat is not None and lon is not None:
        url = CENSUS_GEO + "/coordinates?" + urllib.parse.urlencode({"x": f"{lon:.6f}", "y": f"{lat:.6f}", **params})
    elif address:
        url = CENSUS_GEO + "/onelineaddress?" + urllib.parse.urlencode({"address": address, **params})
    else:
        return lat, lon, None
    try:
        data = http_get_json(url, timeout=20)
    except FetchError:
        return (*hit[:3], None) if hit else (lat, lon, None, None)    # keep what an earlier lookup found
    res = data.get("result") or {}
    geos = res.get("geographies")
    if geos is None:
        matches = res.get("addressMatches") or []
        if not matches:
            cache[key] = [lat, lon, None, None]
            return lat, lon, None, None
        geos = matches[0].get("geographies") or {}
        coords = matches[0].get("coordinates") or {}
        lat, lon = coords.get("y", lat), coords.get("x", lon)
    places = geos.get("Incorporated Places") or []
    town = (places[0].get("BASENAME") or places[0].get("NAME")) if places else "Unincorporated"
    counties = geos.get("Counties") or []
    county = None
    if counties:
        c = counties[0]
        sf, cf = str(c.get("STATE") or ""), str(c.get("COUNTY") or "")
        county = {"name": c.get("BASENAME") or c.get("NAME") or "", "state": STATE_FIPS.get(sf, ""), "fips": sf + cf}
    cache[key] = [lat, lon, town, county]
    time.sleep(0.2)
    return lat, lon, town, county


# ---------------------------------------------------------------------------
# RentCast (counts and caps calls)
# ---------------------------------------------------------------------------
# RentCast's quota resets on your billing date. Until you tell the tool that day (usage --reset-day),
# it counts the last 31 days. "Points" below means RentCast requests.
WINDOW_DAYS = 31
LOOKUP_MAX_AGE = 30              # days a looked-up house's tax record and rent estimate are reused for free


def usage_state():
    u = load_json(data_path("rentcast_usage.json"), {})
    return u if isinstance(u, dict) else {}


def usage_log(state=None):
    calls = (state if state is not None else usage_state()).get("calls")
    return [t for t in calls if isinstance(t, (int, float))] if isinstance(calls, list) else []


def _on_day(year, month, day):
    return dt.date(year, month, min(day, calendar.monthrange(year, month)[1]))


def period(state=None, now=None):
    """(start timestamp, start date or None, next reset date or None) of the current billing period."""
    state = state if state is not None else usage_state()
    now = now or time.time()
    day = state.get("reset_day")
    if not isinstance(day, int) or not 1 <= day <= 31:
        return now - WINDOW_DAYS * 86400, None, None
    today = dt.date.fromtimestamp(now)
    begin = _on_day(today.year, today.month, day)
    if begin > today:
        y, m = (today.year, today.month - 1) if today.month > 1 else (today.year - 1, 12)
        begin = _on_day(y, m, day)
    y, m = (begin.year, begin.month + 1) if begin.month < 12 else (begin.year + 1, 1)
    return time.mktime(begin.timetuple()), begin, _on_day(y, m, day)


def period_label(state=None):
    _, begin, _ = period(state)
    return f"since {begin.strftime('%b')} {begin.day}" if begin else f"in the last {WINDOW_DAYS} days"


def usage_used(state=None):
    state = state if state is not None else usage_state()
    start, _, _ = period(state)
    calls = usage_log(state)
    sync = state.get("synced")
    if isinstance(sync, dict) and isinstance(sync.get("at"), (int, float)) and sync["at"] >= start:
        return int(sync.get("used", 0)) + sum(1 for t in calls if t > sync["at"])
    return sum(1 for t in calls if t >= start)


def usage_check(cap, n=1):
    used = usage_used()
    if used + n > cap:
        raise BudgetError(f"{used} points used {period_label()}, and this tool's cap is {cap}. "
                          f"Raise --max-calls to allow more, or reuse a saved search with --from-cache.")


def usage_add(n=1):
    state = usage_state()
    keep = time.time() - 2 * WINDOW_DAYS * 86400
    state["calls"] = [t for t in usage_log(state) if t >= keep] + [time.time()] * n
    save_json(data_path("rentcast_usage.json"), state)


def usage_text():
    state = usage_state()
    used = usage_used(state)
    left = max(0, FREE_CALLS_PER_MONTH - used)
    extra = max(0, used - FREE_CALLS_PER_MONTH)
    text = f"{used} of {FREE_CALLS_PER_MONTH} free points used {period_label(state)}, {left} left"
    if extra:
        text += f"; {extra} paid, about ${extra * OVERAGE_PER_CALL:.2f}"
    return text


def plural(n, word="point"):
    return f"{n} {word}{'' if n == 1 else 's'}"


def usage_report(state=None):
    state = state if state is not None else usage_state()
    _, begin, nxt = period(state)
    lines = [f"Points: {usage_text()}.",
             (f"Your free {FREE_CALLS_PER_MONTH} come back on {nxt.strftime('%b')} {nxt.day}, {nxt.year}."
              if nxt else f"Counting the last {WINDOW_DAYS} days. To count from your real reset date, set it once "
                          f"from RentCast's dashboard:  py listing_finder.py usage --reset-day 5  (your day)"),
             f"Past the free {FREE_CALLS_PER_MONTH}: about ${OVERAGE_PER_CALL:.2f} a point. "
             f"This tool stops at {DEFAULT_CALL_CAP} unless you pass --max-calls.",
             "",
             "What each command costs (it asks before spending):",
             "  rentcast or find (a new search) ....... 1",
             "  search (a home for yourself) .......... 1",
             "  --lookup N ............................ 2 for each of the best N not looked up "
             f"in the last {LOOKUP_MAX_AGE} days",
             "  rents (refit local rents) ............. 2",
             "  rentcast --campus region .............. 1 per search area (campuses lists them), plus 2 per area",
             "                                          the first time a campus there needs rent data",
             "  any --from-cache rerun, redfin, text, usage,",
             "  assign_house.py, actual_cost.py, plan_model.py ... 0",
             "",
             "If this doesn't match RentCast's dashboard:  py listing_finder.py usage --set-used 43  (their number)"]
    return "\n".join(lines)


def confirm_spend(args, cost, parts, exact=True):
    """Say how many points are left and what this step will use, then ask. True means go ahead."""
    if cost <= 0:
        return True
    state = usage_state()
    used = usage_used(state)
    left = max(0, FREE_CALLS_PER_MONTH - used)
    upto = "" if exact else "up to "
    print()
    print(f"Points: {used} of your {FREE_CALLS_PER_MONTH} free used {period_label(state)}, {left} left.")
    print(f"This uses {upto}{plural(cost)}:")
    for part in parts:
        print(f"  - {part}")
    paid = max(0, used + cost - FREE_CALLS_PER_MONTH) - max(0, used - FREE_CALLS_PER_MONTH)
    if paid:
        print(f"  {upto.capitalize()}{plural(paid)} of that {'is' if paid == 1 else 'are'} past your free "
              f"{FREE_CALLS_PER_MONTH}: about ${paid * OVERAGE_PER_CALL:.2f}.")
    else:
        print(f"  Afterwards you'd have {'at least ' if upto else ''}{left - cost} free left.")
    if used + cost > args.max_calls:
        raise BudgetError(f"that would go past this tool's cap of {args.max_calls} points {period_label(state)}. "
                          f"Ask for fewer, or pass --max-calls with a higher number.")
    if getattr(args, "yes", False):
        print("  Going ahead (--yes).")
        return True
    try:
        answer = input(f"Use {upto}{plural(cost)}? (y/N): ")
    except EOFError:
        answer = ""
    if answer.strip().lower() in ("y", "yes"):
        return True
    print("Nothing spent.")
    return False


def rentcast_key(args):
    key = args.key or os.environ.get("RENTCAST_API_KEY", "")
    if not key:
        sys.exit("No RentCast key. In PowerShell run:  $env:RENTCAST_API_KEY = \"your-key\"   (free at rentcast.io)")
    return key


def rentcast_get(args, path, params):
    usage_check(args.max_calls)
    url = RENTCAST_BASE + path + "?" + urllib.parse.urlencode(params, safe="|:*", quote_via=urllib.parse.quote)
    for attempt, wait in enumerate((3, 10, None)):
        try:
            data = http_get_json(url, {"X-Api-Key": rentcast_key(args)}, timeout=90)
            break
        except RetryableError as e:
            if wait is None:
                raise FetchError(f"{e} (tried 3 times)") from None
            print(f"    ! {e}; trying again in {wait} seconds")
            time.sleep(wait)
    usage_add()
    return data


def as_list(data):
    return data if isinstance(data, list) else (data.get("data") or data.get("listings") or []) if isinstance(data, dict) else []


def sale_params(args, lat, lon, radius):
    types = [norm_type(t) for t in args.types.split(",") if t.strip()]
    params = {
        "latitude": f"{lat:.6f}", "longitude": f"{lon:.6f}", "radius": f"{radius:g}",
        "status": "Active", "limit": 500, "propertyType": "|".join(types),
    }
    if args.min_beds or args.max_beds:
        params["bedrooms"] = f"{args.min_beds or 0}:{args.max_beds if args.max_beds else '*'}"
    if getattr(args, "min_baths", None):
        params["bathrooms"] = f"{args.min_baths:g}:*"
    if args.min_price or args.max_price:
        params["price"] = f"{int(args.min_price) if args.min_price else '*'}:{int(args.max_price) if args.max_price else '*'}"
    if args.days_old:
        params["daysOld"] = f"*:{args.days_old}"
    return params


def rentcast_search(args, campus):
    params = sale_params(args, campus["lat"], campus["lon"], args.radius)
    items = as_list(rentcast_get(args, "/listings/sale", params))
    os.makedirs(data_path("cache"), exist_ok=True)
    tag = hashlib.md5(json.dumps(params, sort_keys=True).encode()).hexdigest()[:6]
    path = data_path(os.path.join("cache", f"rentcast_{campus['key']}_{stamp()}_{tag}.json"))
    save_json(path, items)
    print(f"RentCast: {len(items)} listings for sale ({usage_text()}). Saved to {path}")
    if len(items) >= 500:
        print("  ! 500 results is the most one request returns; narrow --radius or --max-price to see the rest.")
    return items


def rentcast_record(args, address):
    """County assessment and the last tax bill for one address (1 request)."""
    data = rentcast_get(args, "/properties", {"address": address})
    rec = data[0] if isinstance(data, list) and data else (data if isinstance(data, dict) else {})
    out = {}
    taxes = (rec or {}).get("propertyTaxes") or {}
    if taxes:
        last = max(taxes.values(), key=lambda t: t.get("year", 0))
        out["tax_listed"], out["tax_listed_year"] = num(last.get("total")), last.get("year")
    assess = (rec or {}).get("taxAssessments") or {}
    if assess:
        last = max(assess.values(), key=lambda t: t.get("year", 0))
        out["assessed"], out["assessed_year"] = num(last.get("value")), last.get("year")
    return out


def rentcast_rent(args, L):
    """RentCast's long-term rent estimate for the whole house (1 request)."""
    params = {"address": L["address"], "propertyType": L["property_type"] or "Single Family",
              "bedrooms": int(L["beds"]), "compCount": 15}
    if L.get("baths"):
        params["bathrooms"] = f"{L['baths']:g}"
    if L.get("sqft"):
        params["squareFootage"] = int(L["sqft"])
    data = rentcast_get(args, "/avm/rent/long-term", params)
    if not isinstance(data, dict) or not num(data.get("rent")):
        return None
    return {"rent": num(data["rent"]), "low": num(data.get("rentRangeLow")), "high": num(data.get("rentRangeHigh")),
            "comps": len(data.get("comparables") or [])}


def from_rentcast(item):
    hoa = item.get("hoa") or {}
    addr = item.get("formattedAddress") or ", ".join(
        x for x in (item.get("addressLine1"), item.get("city"), f"{item.get('state', '')} {item.get('zipCode', '')}".strip()) if x)
    return {
        "address": addr, "price": num(item.get("price")), "beds": num(item.get("bedrooms")),
        "baths": num(item.get("bathrooms")), "sqft": num(item.get("squareFootage")),
        "year_built": num(item.get("yearBuilt")), "property_type": norm_type(item.get("propertyType")),
        "hoa": num(hoa.get("fee")) or 0.0, "tax_listed": None, "city": item.get("city") or "",
        "lat": num(item.get("latitude")), "lon": num(item.get("longitude")),
        "days_on_market": num(item.get("daysOnMarket")), "listed": (item.get("listedDate") or "")[:10],
        "status": item.get("status") or "", "mls": item.get("mlsNumber") or "", "source": "RentCast",
        "url": "", "listing_type": item.get("listingType") or "", "lot_sqft": num(item.get("lotSize")),
        **where_is(item), **market_time(item),
    }


def market_time(item):
    """How long the house has really been for sale, its first asking price and how many times it was cut, from
    RentCast's listing history. RentCast restarts daysOnMarket at every price change; a relisting within 60 days
    of the last one counts as the same time on the market."""
    ev = sorted((v for v in (item.get("history") or {}).values()
                 if isinstance(v, dict) and v.get("listedDate") and (v.get("event") or "Sale Listing") == "Sale Listing"),
                key=lambda v: v["listedDate"])
    out = {"market_days": None, "market_since": "", "first_price": None, "price_cuts": 0}
    if not ev:
        return out

    def day(text):
        try:
            return dt.date.fromisoformat(str(text)[:10])
        except ValueError:
            return None
    run = [ev[-1]]
    for v in reversed(ev[:-1]):
        end, nxt = day(v.get("removedDate") or v["listedDate"]), day(run[0]["listedDate"])
        if end is None or nxt is None or (nxt - end).days > 60:
            break
        run.insert(0, v)
    since = day(run[0]["listedDate"])
    seen = day(item.get("lastSeenDate") or "") or dt.date.today()
    prices = [num(v.get("price")) for v in run if num(v.get("price"))]
    if num(item.get("price")) and (not prices or prices[-1] != num(item.get("price"))):
        prices.append(num(item.get("price")))
    out["market_since"] = since.isoformat() if since else ""
    out["market_days"] = max(0, (seen - since).days) if since else None
    out["first_price"] = prices[0] if prices else None
    out["price_cuts"] = sum(1 for a, b in zip(prices, prices[1:]) if b < a)
    return out


# Baltimore City's north, west and east lines are straight; RentCast files many Baltimore County homes with a
# "Baltimore" mailing address under the city (FIPS 24510), which nearly doubles their tax estimate.
BALTIMORE_CITY_BOX = {"west": -76.7115, "east": -76.5294, "south": 39.1972, "north": 39.3722}


def where_is(item):
    """County, state, and whether the house is in Prince George's County (None when RentCast doesn't say)."""
    state = (item.get("state") or "").strip().upper()
    sf, cf = str(item.get("stateFips") or "").strip(), str(item.get("countyFips") or "").strip()
    lat, lon = num(item.get("latitude")), num(item.get("longitude"))
    if sf + cf == "24510" and lat is not None and lon is not None:
        b, tol = BALTIMORE_CITY_BOX, 0.0008
        if lon < b["west"] - tol or lon > b["east"] + tol or lat > b["north"] + tol:
            return {"county": "Baltimore County", "state": "MD", "in_pg": False}    # outside the city's straight lines
        if lat < b["south"] - tol:
            sf = cf = ""         # south of the city: Anne Arundel or Baltimore County, so the Census decides
    if not (sf and cf):          # RentCast sometimes names the wrong county without a code; the Census decides
        return {"county": "", "state": state, "in_pg": None}
    county = (item.get("county") or "").strip()
    state = STATE_FIPS.get(sf, state)
    return {"county": county, "state": state, "in_pg": sf + cf == "24033"}


# ---------------------------------------------------------------------------
# Local rents: RentCast rental listings near campus -> rent per room by distance and bedrooms
# ---------------------------------------------------------------------------
def rent_comps(args, campus, radius=None):
    """Active house rentals near campus, plus last year's (Inactive) ones when RentCast returns them."""
    items = []
    radius = args.radius if radius is None else radius
    os.makedirs(data_path("cache"), exist_ok=True)
    path = data_path(os.path.join("cache", f"rentals_{campus['key']}_{stamp()}.json"))
    for status, extra in (("Active", {}), ("Inactive", {"daysOld": "1:365"})):
        params = {"latitude": f"{campus['lat']:.6f}", "longitude": f"{campus['lon']:.6f}",
                  "radius": f"{radius:g}", "status": status, "limit": 500,
                  "propertyType": "Single Family|Townhouse", "bedrooms": "3:*", **extra}
        try:
            got = as_list(rentcast_get(args, "/listings/rental/long-term", params))
        except FetchError as e:
            if not items:
                raise
            print(f"  ! RentCast didn't return {status.lower()} rentals ({e}); fitting from the active ones")
            break
        print(f"RentCast: {len(got)} {status.lower()} house rentals with 3+ bedrooms")
        items += got
        save_json(path, items)     # keep what came back even if the next request fails
    return items


def solve3(A, y):
    """Least squares for up to 3 columns by the normal equations (small, well-scaled problems)."""
    k = len(A[0])
    M = [[sum(r[i] * r[j] for r in A) for j in range(k)] + [sum(r[i] * v for r, v in zip(A, y))] for i in range(k)]
    for col in range(k):
        piv = max(range(col, k), key=lambda r: abs(M[r][col]))
        if abs(M[piv][col]) < 1e-9:
            raise ValueError("singular")
        M[col], M[piv] = M[piv], M[col]
        for r in range(k):
            if r != col:
                f = M[r][col] / M[col][col]
                M[r] = [a - f * b for a, b in zip(M[r], M[col])]
    return [M[i][k] / M[i][i] for i in range(k)]


def fit_rents(items, campus, radius):
    """rent per room = a + b*miles + c*(bedrooms-5), with the middle half of the market as the band."""
    seen, pts = set(), []
    for it in items:
        rent, beds = num(it.get("price")), num(it.get("bedrooms"))
        lat, lon = num(it.get("latitude")), num(it.get("longitude"))
        if not rent or not beds or beds < 3 or lat is None or lon is None:
            continue
        if (it.get("addressLine2") or "").strip():
            continue   # one unit of a house: RentCast often gives it the whole building's bedroom count
        key = it.get("id") or addr_key(it.get("formattedAddress"))
        if key in seen:
            continue
        seen.add(key)
        per = rent / beds
        d = miles_between(campus["lat"], campus["lon"], lat, lon)
        if not 300 <= per <= 3000 or d > radius + 0.5:
            continue
        pts.append({"miles": d, "beds": beds, "per_room": per, "rent": rent,
                    "address": it.get("formattedAddress", ""), "status": it.get("status", "")})
    if not pts:
        return None
    # compare like with like: 4-7 bedroom houses, when there are enough of them (3-bedroom rents run much higher
    # per room and would tilt the fit)
    big = [p for p in pts if 4 <= p["beds"] <= 7]
    if len(big) >= 15:
        pts = big

    def solve(ps):
        y = [p["per_room"] for p in ps]
        if len(ps) >= 15 and len({p["beds"] for p in ps}) > 1:
            a, b, c = solve3([[1.0, p["miles"], p["beds"] - 5] for p in ps], y)
        elif len(ps) >= 5:
            (a, b), c = solve3([[1.0, p["miles"]] for p in ps], y), 0.0
        else:
            a, b, c = percentile(y, 0.5), 0.0, 0.0
        if b > 0:   # farther from campus shouldn't rent for more; treat a rising slope as noise
            b = 0.0
            a = sum(p["per_room"] - c * (p["beds"] - 5) for p in ps) / len(ps)
        return a, b, c
    a, b, c = solve(pts)
    res = [p["per_room"] - (a + b * p["miles"] + c * (p["beds"] - 5)) for p in pts]
    mad = percentile([abs(r) for r in res], 0.5) or 1.0
    kept = [p for p, r in zip(pts, res) if abs(r) <= 3 * mad] or pts
    if len(kept) < len(pts):
        a, b, c = solve(kept)
    # where a bedroom count has enough houses, its own median beats the straight line
    by_beds = {}
    for nb in sorted({int(p["beds"]) for p in kept}):
        vals = [p["per_room"] - b * p["miles"] for p in kept if int(p["beds"]) == nb]
        if len(vals) >= 8:
            by_beds[str(nb)] = round(percentile(vals, 0.5), 2)

    def model(p):
        base = by_beds.get(str(int(p["beds"])))
        return (base if base is not None else a + c * (p["beds"] - 5)) + b * p["miles"]
    res = [p["per_room"] - model(p) for p in kept]
    near = sorted(kept, key=lambda p: p["miles"])[:8]
    return {"as_of": stamp(), "year": dt.date.today().year, "n": len(kept), "dropped": len(pts) - len(kept),
            "a": round(a, 2), "b": round(b, 2), "c": round(c, 2), "by_beds": by_beds,
            "lo": round(percentile(res, 0.25), 2), "hi": round(percentile(res, 0.75), 2),
            "d_min": round(min(p["miles"] for p in kept), 2), "d_max": round(max(p["miles"] for p in kept), 2),
            "b_min": int(min(p["beds"] for p in kept)), "b_max": int(max(p["beds"] for p in kept)),
            "campus": campus["name"], "radius": radius,
            "source": "RentCast rental listings near campus: whole-house rent divided by bedrooms",
            "examples": [{k: (round(v, 2) if isinstance(v, float) else v) for k, v in p.items()} for p in near]}


def run_rent_fit(args, campus):
    items = rent_comps(args, campus)
    fit = fit_rents(items, campus, args.radius)
    if not fit:
        print("  ! no usable rentals came back; keeping the old rent assumptions.")
        return None
    save_json(data_path("rent_fit.json"), fit)
    f = fit
    print(f"Local rent fit from {f['n']} rentals ({f['dropped']} outliers left out), saved to rent_fit.json:")
    for d in (0.5, 1, 1.5, 2, 3):
        mid = PM.fitted_rent(f, d, 5) if PM else f["a"] + f["b"] * d
        print(f"  5-bed house {d:g} mi from campus: ${mid:,.0f} per room (market ${mid + f['lo']:,.0f}-${mid + f['hi']:,.0f})")
    for nb, v in sorted(f.get("by_beds", {}).items(), key=lambda x: int(x[0])):
        print(f"  {nb}-bed houses: ${v + f['b'] * 1.5:,.0f} per room at 1.5 mi")
    if not f["b"]:
        print("  rents don't fall with distance inside this radius, so distance doesn't change the estimate")
    return fit


def rent_fit_is_stale():
    f = load_json(data_path("rent_fit.json"), None)
    try:
        return (dt.date.today() - dt.date.fromisoformat(f["as_of"])).days > RENT_FIT_MAX_AGE
    except (TypeError, KeyError, ValueError):
        return True


# ---------------------------------------------------------------------------
# Redfin "Download All" CSV (a file you download yourself)
# ---------------------------------------------------------------------------
def from_redfin_file(path):
    text = PM.read_text(path) if PM else open(path, encoding="utf-8-sig").read()
    rows = list(csv.DictReader(text.splitlines()))
    out = []

    def pick(row, *names):
        for n in names:
            for k, v in row.items():
                if k and k.strip().upper() == n:
                    return v
        return None
    for row in rows:
        price, beds = num(pick(row, "PRICE")), num(pick(row, "BEDS"))
        if price is None or beds is None:
            continue  # Redfin adds a disclaimer line; skip anything without price and beds
        street = (pick(row, "ADDRESS") or "").strip()
        city = (pick(row, "CITY") or "").strip()
        state = (pick(row, "STATE OR PROVINCE", "STATE") or "").strip()
        zipc = (pick(row, "ZIP OR POSTAL CODE", "ZIP") or "").strip()
        url = next((v for k, v in row.items() if k and k.strip().upper().startswith("URL")), "") or ""
        out.append({
            "address": ", ".join(x for x in (street, city, f"{state} {zipc}".strip()) if x),
            "price": price, "beds": beds, "baths": num(pick(row, "BATHS")), "sqft": num(pick(row, "SQUARE FEET")),
            "year_built": num(pick(row, "YEAR BUILT")), "property_type": norm_type(pick(row, "PROPERTY TYPE")),
            "hoa": num(pick(row, "HOA/MONTH")) or 0.0, "tax_listed": None, "city": city,
            "lat": num(pick(row, "LATITUDE")), "lon": num(pick(row, "LONGITUDE")),
            "days_on_market": num(pick(row, "DAYS ON MARKET")), "listed": "",
            "status": (pick(row, "STATUS") or "").strip(), "mls": (pick(row, "MLS#") or "").strip(),
            "source": "Redfin export", "url": url.strip(),
        })
    print(f"Redfin file: {len(out)} listings read from {path}")
    return out


# ---------------------------------------------------------------------------
# Pasted plain text
# ---------------------------------------------------------------------------
def from_text_file(path):
    if not PM:
        sys.exit("Reading pasted text needs plan_model.py in the same folder.")
    out = []
    for block in PM.split_listings(PM.read_text(path)):
        d = PM.parse_listing_text(block)
        if "price" not in d or "beds" not in d:
            print(f"  ! skipped a block without a price or bedrooms: {block.strip()[:70]}...")
            continue
        computed = d.get("tax_computed")
        out.append({
            "address": d.get("address", ""), "price": d["price"], "beds": float(d["beds"]), "baths": None,
            "sqft": None, "year_built": d.get("year_built"), "property_type": norm_type(d.get("ptype", "")),
            "hoa": d.get("hoa", 0.0), "tax_listed": None if computed else d.get("tax"),
            "tax_given": d.get("tax") if computed else None, "town": d.get("town"),
            "city": (d.get("address", "").split(",")[-2].strip() if d.get("address", "").count(",") >= 2 else ""),
            "lat": None, "lon": None, "distance_given": d.get("distance"), "rent_given": d.get("rent_per_room"),
            "rent_low": d.get("rent_low"), "rent_high": d.get("rent_high"),
            "days_on_market": None, "listed": "", "status": "", "mls": "", "source": "pasted text", "url": "",
            "raw_type": d.get("ptype", ""),
        })
    print(f"Text file: {len(out)} listings read from {path}")
    return out


# ---------------------------------------------------------------------------
# Filter, locate, price, score, write
# ---------------------------------------------------------------------------
def prepare(listings, campus, args):
    cache = load_json(data_path("geocode_cache.json"), {})
    allowed = {norm_type(t) for t in args.types.split(",") if t.strip()}
    kept, seen, dropped = [], set(), {}

    def drop(reason):
        dropped[reason] = dropped.get(reason, 0) + 1
    for L in listings:
        k = addr_key(L["address"])
        if k and k in seen:
            drop("duplicate")
            continue
        if L.get("status") and L["status"].lower() not in ("active", "for sale", "coming soon", "active under contract"):
            drop(f"status {L['status']}")
            continue
        if L["property_type"] and allowed and L["property_type"] not in allowed:
            drop(f"type {L['property_type']}")
            continue
        if L["beds"] is None or L["beds"] < args.min_beds or (args.max_beds and L["beds"] > args.max_beds):
            drop("bedrooms")
            continue
        if L["price"] is None or (args.max_price and L["price"] > args.max_price) or (args.min_price and L["price"] < args.min_price):
            drop("price")
            continue
        if not args.no_geocode and not L.get("town") and L.get("in_pg") is not False:
            lat, lon, town, county = census_lookup(L["lat"], L["lon"], L["address"], cache,
                                                   need_county=L.get("in_pg") is None)
            L["lat"], L["lon"] = lat, lon
            if L.get("in_pg") is None and county:
                L["county"], L["state"] = county["name"], county["state"] or L.get("state", "")
                L["in_pg"] = county["fips"] == "24033"
            L["town"] = town if L.get("in_pg") is not False else None
            L["town_source"] = "Census geocoder" if town else ""
        if not L.get("town") and PM and PM.town_key(L.get("city")):
            L["town"], L["town_source"] = PM.town_key(L["city"]), "mailing city (unconfirmed)"
        if L.get("distance_given") is not None:
            L["distance"] = L["distance_given"]
        elif campus is None:
            L["distance"] = None
        else:
            L["distance"] = (round(miles_between(campus["lat"], campus["lon"], L["lat"], L["lon"]), 2)
                             if L["lat"] is not None and L["lon"] is not None else None)
        if L["distance"] is not None and L["distance"] > args.radius:
            drop("too far")
            continue
        after = getattr(args, "built_after", None)
        if after and not L.get("year_built"):
            drop("no year built listed")
            continue
        if after and L["year_built"] < after:
            drop(f"built before {after}")
            continue
        baths = getattr(args, "min_baths", None)
        if baths and (L.get("baths") or 0) < baths:
            drop(f"fewer than {baths:g} baths")
            continue
        seen.add(k)
        kept.append(L)
    save_json(data_path("geocode_cache.json"), cache)
    args.dropped = dropped
    if dropped and not getattr(args, "quiet_filters", False):
        print("Filtered out: " + ", ".join(f"{v} {k}" for k, v in sorted(dropped.items(), key=lambda x: -x[1])))
    return kept


def local_tax_rate(L):
    """(percent, where it comes from) for a house outside Prince George's County, or (None, None)."""
    st, county = (L.get("state") or "").upper(), (L.get("county") or "").lower()
    for s_, c_, rate, label in COUNTY_TAX:
        if s_ == st and c_ in county:
            return rate, label
    if st in STATE_TAX:
        return STATE_TAX[st], f"{st} statewide average {STATE_TAX[st]:.2f}%"
    return None, None


def load_caps():
    caps = load_json(data_path(CAPS_FILE), None)
    return caps if isinstance(caps, dict) else dict(CAPS_DEFAULT)


def occupancy_cap(L, cfg, caps=None):
    """(unrelated tenants allowed once you move out, where that number comes from, whether it's assumed)."""
    if L.get("in_pg") is not False:
        return cfg["max_unrelated"], "Prince George's County limit", False
    caps = caps if caps is not None else load_caps()
    low = {str(k).strip().lower(): v for k, v in caps.items()}
    st = (L.get("state") or "").upper()
    county = re.sub(r"\s+county$", "", (L.get("county") or "").strip(), flags=re.I)
    for key in (f"{st}:{L.get('city') or ''}", f"{st}:{county}", f"{st}:{county} county", st):
        v = low.get(key.lower())
        if isinstance(v, (int, float)) and v > 0:
            return int(v), f"{CAPS_FILE}: {key}", False
    return int(caps.get("default", 4)), "assumed", True


def listing_cfg(cfg, L, fits=None):
    """The plan's settings for one house: its campus's rent fit and its town's tenant limit."""
    cap, src, assumed = occupancy_cap(L, cfg)
    L["max_unrelated"], L["cap_source"], L["cap_assumed"] = cap, src, assumed
    fit = (fits or {}).get(L.get("campus_key")) if L.get("campus_key") else None
    if cap == cfg["max_unrelated"] and not fit:
        return cfg
    c = dict(cfg)
    c["max_unrelated"] = cap
    if fit:
        c["rent_fit"] = fit
    return c


def price_house(L, cfg):
    """The tax a new owner would pay and the rent per room the market pays, with where each number came from."""
    if L.get("in_pg") is False and L.get("tax_given") is None:
        rate, label = local_tax_rate(L)
        if rate is None:
            rate, label = cfg["tax_rate"] * 100, "the plan's rate (state unknown)"
        L["tax_rough"] = "statewide" in label or "plan's rate" in label
        if L.get("assessed"):
            est = L["assessed"] * rate / 100
            L["tax_rough"] = False
            if L.get("tax_listed") and L["tax_listed"] > est:
                L["tax"], L["tax_source"] = L["tax_listed"], "the owner's last bill (higher than the rate estimate)"
            else:
                L["tax"], L["tax_source"] = est, f"{label} x county assessment ${L['assessed']:,.0f}"
        else:
            est = L["price"] * rate / 100
            if L.get("tax_listed") and L["tax_listed"] > est:
                L["tax"], L["tax_source"] = L["tax_listed"], "the listing's bill (higher than the rate estimate)"
            else:
                L["tax"], L["tax_source"] = est, f"{label} x price (no assessment looked up)"
        price_rent(L, cfg)
        return
    fy = PM.TAX_TABLE["fiscal_year"]
    known = PM.town_key(L.get("town"))
    town = known or cfg["plan_jurisdiction"]
    rate = PM.total_tax_rate(town)
    if not known:
        town = f"{town} (town unknown)"
    if L.get("tax_given") is not None:          # already computed by an earlier run (the finder's own .txt)
        L["tax"], L["tax_source"] = L["tax_given"], "from the file"
    elif L.get("assessed"):
        L["tax"] = L["assessed"] * rate / 100
        L["tax_source"] = f"FY{fy} {town} rate {rate:.3f} per $100 x county assessment ${L['assessed']:,.0f}"
    else:
        est = L["price"] * rate / 100
        if L.get("tax_listed") and L["tax_listed"] > est:
            L["tax"], L["tax_source"] = L["tax_listed"], "the listing's bill (higher than the rate estimate)"
        else:
            L["tax"], L["tax_source"] = est, f"FY{fy} {town} rate {rate:.3f} per $100 x price (no assessment looked up)"
    price_rent(L, cfg)


def price_rent(L, cfg):
    k = (1 + cfg["rent_growth"]) ** max(0, cfg["start_year"] - dt.date.today().year)
    beds = int(L["beds"])
    if L.get("rent_given") is not None and L.get("rent_low") is not None:
        L["rent"], L["rent_source"] = L["rent_given"], "from the file"
    elif L.get("avm"):
        a = L["avm"]
        L["rent"] = a["rent"] / beds * k
        L["rent_low"] = (a["low"] or a["rent"] * 0.92) / beds * k
        L["rent_high"] = (a["high"] or a["rent"] * 1.08) / beds * k
        L["rent_source"] = f"RentCast estimate for this house, ${a['rent']:,.0f}/mo whole house from {a['comps']} comps"
    elif L.get("rent_given") is not None:
        L["rent"], L["rent_source"] = L["rent_given"], "from the listing text"
        L["rent_low"], L["rent_high"] = PM.market_band(cfg, L["rent"])
    else:
        d = L.get("distance") if L.get("distance") is not None else cfg["typical_distance_mi"]
        L["rent"] = PM.rent_for_distance(cfg, d, beds)
        L["rent_low"], L["rent_high"] = PM.market_band(cfg, L["rent"], d, beds)
        L["rent_source"] = (f"local fit for {d:.2f} mi" if cfg.get("rent_fit") else f"distance estimate for {d:.2f} mi")


METHOD_LABEL = {"student": "rooms to students", "family": "the whole house to a family",
                "sober": "a sober living home", "flip": "a flip (buy, fix, sell)"}
NEEDS_RENTS = ("student", "family")


def area_ppsf(listings):
    """Median asking price per square foot in each search area, and over all: a rough resale guide for flips."""
    by, allv = {}, []
    for L in listings:
        if L.get("sqft") and L["sqft"] > 300 and L.get("price"):
            v = L["price"] / L["sqft"]
            by.setdefault(L.get("campus_key") or "_", []).append(v)
            allv.append(v)
    med = lambda v: sorted(v)[len(v) // 2] if v else None  # noqa: E731
    return {k: med(v) for k, v in by.items() if len(v) >= 5}, med(allv)


def flip_fit(cfg, L, ppsf, pct):
    """Score one listing as a flip: resale estimated from the area's price per square foot."""
    arv = L["sqft"] * ppsf
    repairs = arv * pct / 100
    o = PM.flip_offer(cfg, arv, repairs, price=L["price"])
    mid = (o["offer_target"] + o["offer_breakeven"]) / 2
    p = L["price"]
    verdict = ("STRONG FIT" if p <= o["offer_target"] else "FIT (minimum)" if p <= mid
               else "BREAK-EVEN ONLY" if p <= o["offer_breakeven"] else "NO FIT")
    blank = {"min": 0, "max": 0, "be": 0, "short": False}
    flags = [f"resale estimated at ${ppsf:,.0f}/sq ft, the median asking price per sq ft of this search's listings: "
             f"get sold comps for a renovated house from an agent before offering",
             f"repairs assumed at {pct:g}% of resale (${repairs:,.0f}): get a contractor's bid"]
    if L["price"] / L["sqft"] < 0.5 * ppsf:
        flags.append(f"asking is under half the area's price per sq ft: likely a gut job, so repairs could run far "
                     f"above {pct:g}%")
    return {"verdict": verdict, "method": "flip", "price": p, "beds": int(L["beds"]),
            "rent_ratio": (p + repairs) / arv, "breakeven_ratio": (o["offer_breakeven"] + repairs) / arv,
            "target_ratio": cfg["flip_target_ratio"], "min_ratio": (mid + repairs) / arv,
            "rental_cash_flow": o["profit_at_price"], "live_in_cash_flow": 0.0,
            "live_range": blank, "rental_range": blank, "rent_needed_per_room": 0.0,
            "max_price_strong": o["offer_target"], "max_price_fit": mid, "max_price_breakeven": o["offer_breakeven"],
            "arv": arv, "repairs": repairs, "ppsf": ppsf, "profit": o["profit_at_price"],
            "profit_at_target": o["profit_at_target"], "flags": flags, "rent_unit": "flip", "units": 0}


def score(listings, cfg, args):
    fits = getattr(args, "rent_fits", None)
    method = getattr(args, "method_resolved", None)
    if method == "flip":
        by_area, overall = area_ppsf(listings)
    for L in listings:
        if not PM:
            L["fit"] = None
            continue
        if method == "flip":
            ppsf = by_area.get(L.get("campus_key") or "_", overall)
            if not L.get("sqft") or not ppsf:
                L["fit"] = None      # no square footage: can't estimate a resale price
                continue
            price_house(L, listing_cfg(cfg, L, fits))
            L["fit"] = flip_fit(cfg, L, ppsf, getattr(args, "repairs_pct", 20.0))
            continue
        if (fits is not None and L.get("campus_key") and L["campus_key"] not in fits and not L.get("avm")
                and (method or "student") in NEEDS_RENTS):
            L["fit"] = None      # region search: no rent data for this campus yet
            continue
        c = listing_cfg(cfg, L, fits)
        price_house(L, c)
        rent = args.rent if args.rent else L["rent"]
        low, high = (None, None) if args.rent else (L["rent_low"], L["rent_high"])
        L["fit"] = PM.fit_listing(c, L["price"], int(L["beds"]), rent, L["tax"], L["hoa"] or 0.0,
                                  args.year, L.get("distance"), L.get("raw_type") or L["property_type"],
                                  int(L["year_built"]) if L.get("year_built") else None, L["address"],
                                  L.get("town"), low, high)
        extra = []
        if L.get("cap_assumed"):
            place = L.get("city") or L.get("county") or "the town"
            extra.append(f"scored with {L['max_unrelated']} unrelated tenants: check {place}'s limit and put it in "
                         f"{CAPS_FILE}")
        if L.get("tax_rough"):
            extra.append("tax is a rough statewide estimate; --lookup gets the county's record")
        kept = [x for x in L["fit"]["flags"] if not (L.get("cap_assumed") and "unrelated tenants allowed" in x)]
        L["fit"]["flags"] = kept + extra
    listings.sort(key=lambda L: (VERDICT_ORDER[L["fit"]["verdict"]] if L["fit"] else 4,
                                 -(L["fit"]["rental_cash_flow"] if L["fit"] else 0)))
    return listings


# ---------------------------------------------------------------------------
# Region search: every campus within --within miles, nearby campuses sharing one search area
# ---------------------------------------------------------------------------
def region_campuses(args):
    import campuses as CP
    frm = CP.origin(args.origin)
    rows, source = CP.load(HERE, refresh=args.refresh_campuses)
    picked = CP.select(rows, args.states, args.within, args.min_students, frm, args.only, args.residential)
    return CP, frm, picked, source


def fit_is_fresh(f, radius):
    try:
        return ((dt.date.today() - dt.date.fromisoformat(f["as_of"])).days <= RENT_FIT_MAX_AGE
                and f.get("campus_radius", radius) >= radius)
    except (TypeError, KeyError, ValueError):
        return False


def run_region(args, cfg):
    """Search near every campus in the region, score each house with its own campus's rents, write the files."""
    if args.from_cache:
        saved = load_json(args.from_cache, {})
        if not isinstance(saved, dict) or "areas" not in saved:
            sys.exit(f"{args.from_cache} isn't a saved region search (cache\\region_*.json).")
        picked, areas, raw = saved["campuses"], saved["areas"], saved["items"]
        frm_label = saved.get("from", "Baltimore County")
        args.radius = saved.get("radius", args.radius)
        print(f"Using saved region search {args.from_cache}: {len(raw)} listings near {len(picked)} campuses "
              f"(no request made)")
        approved = False
    else:
        CP, frm, picked, source = region_campuses(args)
        frm_label = frm[0]
        if not picked:
            sys.exit("No campuses match those filters. Try a bigger --within, more --states or a lower --min-students.")
        areas = CP.clusters(picked, args.cluster_miles, args.radius)
        print(f"{len(picked)} campuses within {args.within:g} mi of {frm_label}, in {len(areas)} search areas "
              f"(campus list: {source}).")
        parts = [f"1 for each of {len(areas)} search areas (nearby campuses share one; "
                 f"py listing_finder.py campuses lists them)"]
        if args.lookup:
            parts.append(f"up to {2 * args.lookup} for the closer look at the best {args.lookup} (2 each; houses "
                         f"looked up in the last {LOOKUP_MAX_AGE} days are free)")
        parts.append("later, 2 per area for rent data where a campus has houses and no recent rent data "
                     "(asked separately)")
        if not confirm_spend(args, len(areas) + 2 * args.lookup, parts, exact=not args.lookup):
            return
        approved = True
        raw, failed = [], []
        os.makedirs(data_path("cache"), exist_ok=True)
        tag = hashlib.md5(json.dumps([sale_params(args, 0, 0, 0), args.states, args.within, args.min_students,
                                      args.only], sort_keys=True).encode()).hexdigest()[:6]
        path = data_path(os.path.join("cache", f"region_{stamp()}_{tag}.json"))
        for i, a in enumerate(areas, 1):
            try:
                got = as_list(rentcast_get(args, "/listings/sale", sale_params(args, a["lat"], a["lon"], a["radius"])))
            except BudgetError:
                raise
            except FetchError as e:
                print(f"  {i}/{len(areas)} {a['name']} area: skipped ({e})")
                failed.append(a["name"])
                continue
            print(f"  {i}/{len(areas)} {a['name']} area ({a['radius']:g} mi): {len(got)} listings")
            if len(got) >= 500:
                print("    ! 500 is the most one request returns; lower --max-price or --cluster-miles to see the rest")
            for it in got:
                it["_area"] = a["key"]
            raw += got
            save_json(path, {"made": stamp(), "from": frm_label, "radius": args.radius, "campuses": picked,
                             "areas": areas, "items": raw})      # saved after every area, so nothing is lost
        if not raw:
            sys.exit("Stopped: no search area came back. Nothing was saved; try again in a few minutes.")
        print(f"Saved the search to {path} ({usage_text()})")
        if failed:
            print(f"  ! {len(failed)} areas didn't come back: {', '.join(failed)}. The rest are saved and used below; "
                  f"rerun later with --only to cover those campuses.")
    by_key = {c["key"]: c for c in picked}
    listings, no_spot = [], 0
    for it in raw:
        L = from_rentcast(it)
        if L["lat"] is None or L["lon"] is None:
            no_spot += 1
            continue
        near = min(picked, key=lambda c: miles_between(c["lat"], c["lon"], L["lat"], L["lon"]))
        L["distance_given"] = round(miles_between(near["lat"], near["lon"], L["lat"], L["lon"]), 2)
        L["campus"], L["campus_key"], L["campus_state"] = near["name"], near["key"], near["state"]
        listings.append(L)
    if no_spot:
        print(f"Left out {no_spot} listings without a map location.")
    kept = prepare(listings, None, args)

    # rents: each campus with houses needs local rent data; one pair of requests covers a whole area
    fits = load_json(data_path("rent_fits.json"), {})
    wanted = {L["campus_key"] for L in kept if L.get("campus_key")}
    stale = {k for k in wanted if not fit_is_fresh(fits.get(k), args.radius)}
    need = [a for a in areas if stale & set(a["campuses"])]
    if getattr(args, "method_resolved", None) not in (None,) + NEEDS_RENTS:
        need = []            # sober homes and flips don't use room rents
    if need and confirm_spend(args, 2 * len(need), [
            f"2 for each of {len(need)} areas with houses but no recent rent data: "
            + ", ".join(a["name"] for a in need[:6]) + (" ..." if len(need) > 6 else "")]):
        for a in need:
            items = rent_comps(args, {"key": f"region_{a['key']}", "lat": a["lat"], "lon": a["lon"]}, a["radius"])
            for k in stale & set(a["campuses"]):
                c = by_key[k]
                fit = fit_rents(items, c, args.radius + 1)
                scope = f"within {args.radius + 1:g} mi"
                if not fit or fit["n"] < 15:
                    fit, scope = fit_rents(items, c, a["radius"] + args.radius), f"the {a['name']} area"
                if fit:
                    fit["campus_radius"], fit["scope"] = args.radius, scope
                    fits[k] = fit
                    mid = PM.fitted_rent(fit, 1.0, int(cfg.get("beds", 5))) if PM else fit["a"]
                    print(f"    {c['name']}: {fit['n']} rentals ({scope}), 5-bed about ${mid:,.0f} a room")
        save_json(data_path("rent_fits.json"), fits)
    args.rent_fits = {k: f for k, f in fits.items() if fit_is_fresh(f, args.radius)}
    score(kept, cfg, args)
    if args.lookup:
        lookups(kept, cfg, args, approved)
    region = {"key": "region", "name": f"{len(picked)} campuses within {getattr(args, 'within', 200):g} mi of "
                                       f"{frm_label}"}
    kept = only_fits(kept, args)
    csv_path, txt_path = write_outputs(kept, region, args, cfg)
    report(kept, region, args, csv_path, txt_path)
    unscored = sum(1 for L in kept if not L.get("fit"))
    if unscored:
        print(f"{unscored} houses weren't scored because their campus has no rent data yet.")


def show_campuses(args):
    CP, frm, picked, source = region_campuses(args)
    areas = CP.clusters(picked, args.cluster_miles, args.radius) if picked else []
    print(f"Campus list: {source}")
    print(f"{len(picked)} campuses within {args.within:g} mi of {frm[0]} ({args.states}; 4-year public and nonprofit"
          + (f"; {args.min_students:,}+ students" if not args.only else "") + "):")
    fits = load_json(data_path("rent_fits.json"), {})
    for c in picked:
        has = " | rents on file" if fit_is_fresh(fits.get(c["key"]), args.radius) else ""
        print(f"  {c['miles']:>5.0f} mi  {c['name']}, {c['city']} {c['state']} ({CP.size_text(c)}){has}")
    need = [a for a in areas if not all(fit_is_fresh(fits.get(k), args.radius) for k in a["campuses"])]
    print(f"\n{len(areas)} search areas (campuses within {args.cluster_miles:g} mi of each other share one).")
    print(f"A region search costs {len(areas)} points, plus up to {2 * len(need)} the first time for rent data "
          f"(only in areas where houses turn up).")


def lookup_key(L):
    return (L.get("address") or "").strip().lower()


def lookup_is_saved(cache, L, today):
    hit = cache.get(lookup_key(L))
    try:
        return bool(hit) and (today - dt.date.fromisoformat(hit["date"])).days <= LOOKUP_MAX_AGE
    except (KeyError, TypeError, ValueError):
        return False


def lookups(listings, cfg, args, approved=False):
    """County record and rent estimate for the best N houses (2 requests each), then score again."""
    n = paid = 0
    cache_file = data_path("lookup_cache.json")
    cache = load_json(cache_file, {})
    today = dt.date.today()
    top = listings[:args.lookup]
    saved = [L for L in top if lookup_is_saved(cache, L, today)]
    new = len(top) - len(saved)
    print()
    print(f"Closer look at the best {len(top)}: {new} new ({plural(2 * new)}), {len(saved)} already looked up (free):")
    for i, L in enumerate(top, 1):
        tag = "saved, free" if L in saved else "new, 2 points"
        print(f"  {i}. {L['address']} ({money0(L['price'])}) - {tag}")
    go = approved or confirm_spend(args, 2 * new,
                                   [f"2 each to look up {plural(new, 'house')} you haven't looked up yet "
                                    f"(county tax record + rent estimate)"]
                                   + ([f"{plural(len(saved), 'house')} looked up in the last "
                                       f"{LOOKUP_MAX_AGE} days: free"] if saved else []),
                                   exact=False)
    if not go and saved:
        print(f"Using the {plural(len(saved), 'saved lookup')} only (free).")
    for L in top:
        key = lookup_key(L)
        hit = cache.get(key)
        if L in saved:
            L.update(hit["record"])
            if hit.get("avm"):
                L["avm"] = hit["avm"]
            n += 1
            continue
        if not go:
            continue
        try:
            record = rentcast_record(args, L["address"])
            L.update(record)
            avm = rentcast_rent(args, L)
            if avm:
                L["avm"] = avm
            cache[key] = {"date": today.isoformat(), "record": record, "avm": avm}
            save_json(cache_file, cache)
            paid += 1
        except BudgetError as e:
            print(f"  ! lookups stopped: {e}")
            break
        except FetchError as e:
            if "HTTP 404" in str(e):
                print(f"  ! no county record or rent estimate for {L['address']}")
                n += 1
                continue
            print(f"  ! lookups stopped: {e}")
            break
        n += 1
    if n:
        print((f"Looked up {plural(n, 'house')}: {paid} new, {n - paid} reused for free."
               if paid else f"Used {plural(n, 'saved lookup')} for free.") + f" Points: {usage_text()}.")
        score(listings, cfg, args)


def money0(v):
    return "n/a" if v is None else f"${v:,.0f}"


def only_fits(listings, args):
    """find: keep the houses that fit the year's curve, unless --show all."""
    if getattr(args, "show", "all") != "fits":
        return listings
    kept = [L for L in listings if L.get("fit") and L["fit"]["verdict"] in ("STRONG FIT", "FIT (minimum)")]
    left = len(listings) - len(kept)
    if left:
        print(f"\n{len(kept)} of {len(listings)} houses fit the {args.year} curve; the other {left} are left out "
              f"(add --show all to see them).")
    return kept


def listing_text(L, campus, rank):
    f = L.get("fit")
    bits = [f"Price: {money0(L['price'])}", f"{int(L['beds'])} bd"]
    if L.get("baths"):
        bits.append(f"{L['baths']:g} ba")
    if L.get("sqft"):
        bits.append(f"{L['sqft']:,.0f} sq ft")
    if L.get("year_built"):
        bits.append(f"built {int(L['year_built'])}")
    if L.get("property_type"):
        bits.append(L["property_type"])
    town = (PM.town_key(L.get("town")) if PM else L.get("town")) or "unknown"
    owner_bill = (f"; current owner's last bill ${L['tax_listed']:,.0f}" + (f" ({L['tax_listed_year']})" if L.get("tax_listed_year") else "")
                  if L.get("tax_listed") else "")
    lines = [f"# {rank}. {f['verdict'] if f else 'NOT SCORED'}",
             L["address"] or "(no address)",
             " | ".join(bits),
             f"HOA: ${L['hoa'] or 0:,.0f}/mo",
             f"Town: {town}" + (f" | {L['town_source']}" if L.get("town_source") else ""),
             (f"Property tax: ${L['tax']:,.0f}/yr ({L.get('tax_source', '')}{owner_bill})" if L.get("tax") is not None
              else "Property tax: not listed"),
             (f"Rent per room: ${L['rent']:,.0f} (market range ${L['rent_low']:,.0f}-${L['rent_high']:,.0f}, "
              f"{L.get('rent_source', '')})" if L.get("rent") is not None else "Rent per room: not estimated"),
             (f"Distance: {L['distance']:.2f} miles to campus: {L.get('campus') or campus['name']}"
              if L.get("distance") is not None else "Distance: unknown")]
    if L.get("in_pg") is False:
        lines.append(f"In Prince George's County: no | County: {L.get('county') or 'unknown'}, {L.get('state') or '?'}")
    if L.get("max_unrelated"):
        lines.append(f"Tenant limit: {L['max_unrelated']} unrelated once you move out ({L.get('cap_source', '')})")
    meta = []
    if L.get("listed"):
        meta.append(f"Listed {L['listed']}")
    if L.get("days_on_market") is not None:
        meta.append(f"{L['days_on_market']:.0f} days on market")
    meta.append(f"Source: {L['source']}")
    if L.get("mls"):
        meta.append(f"MLS {L['mls']}")
    lines.append(" | ".join(meta))
    if L.get("url"):
        lines.append(f"Link: {L['url']}")
    if f and f.get("method") == "flip":
        lines.append(f"# Fit as a flip: {f['verdict']} | resale about ${f['arv']:,.0f} | repairs ${f['repairs']:,.0f} | "
                     f"all-in {f['rent_ratio'] * 100:.0f}% vs {f['target_ratio'] * 100:.0f}% target | profit at asking "
                     f"about ${f['profit']:,.0f}")
        lines.append(f"# Most to offer (listed at {money0(L['price'])}): ${f['max_price_strong']:,.0f} at the target, "
                     f"${f['max_price_breakeven']:,.0f} breaks even")
        for fl in f["flags"]:
            lines.append(f"# ! {fl}")
    elif f and f.get("method") in ("sober", "family"):
        what = f"a sober home, {f['units']} beds" if f["method"] == "sober" else (
            f"a family rental, about ${f['rent_ratio'] * f['price']:,.0f}/mo")
        lines.append(f"# Fit as {what}: {f['verdict']} | ratio {f['rent_ratio'] * 100:.2f}% vs "
                     f"{f['target_ratio'] * 100:.2f}% target | {f['rental_cash_flow']:+,.0f}/mo"
                     + (" | bought in cash" if f.get("cash") else ""))
        lines.append(f"# Most to pay (listed at {money0(L['price'])}): {PM.ceiling_text(f)}")
        for fl in f["flags"]:
            lines.append(f"# ! {fl}")
    elif f:
        lr, rr = f["live_range"], f["rental_range"]

        def charge(r):
            return (f"needs ${r['be']:,.0f}/room to break even" if r["short"]
                    else f"charge ${r['min']:,.0f}-${r['max']:,.0f}")
        lines.append(f"# Fit: {f['verdict']} | rent ratio {f['rent_ratio'] * 100:.2f}% vs {f['target_ratio'] * 100:.2f}% "
                     f"target | as a rental {f['rental_cash_flow']:+,.0f}/mo, {charge(rr)} | living there "
                     f"{f['live_in_cash_flow']:+,.0f}/mo, {charge(lr)} | strong fit at "
                     f"${f['rent_needed_per_room']:,.0f}/room or a price of ${f['max_price_strong']:,.0f}")
        lines.append(f"# Most to pay (listed at {money0(L['price'])}): {PM.ceiling_text(f)}")
        for fl in f["flags"]:
            lines.append(f"# ! {fl}")
    return "\n".join(lines)


def write_outputs(listings, campus, args, cfg):
    base = args.out or data_path(f"found_{campus['key']}_{stamp()}")
    for k in range(2, 50):  # a file open in Excel can't be overwritten: save under the next free name
        try:
            for ext in (".csv", ".txt"):
                if os.path.exists(base + ext):
                    open(base + ext, "a").close()
            break
        except PermissionError:
            print(f"  ! {os.path.basename(base)}.csv is open in another program; saving as a new file instead.")
            base = re.sub(r"_\d+$", "", base) + f"_{k}" if k > 2 else base + "_2"
    csv_path, txt_path = base + ".csv", base + ".txt"
    cols = ["address", "price", "beds", "baths", "sqft", "year_built", "tax", "tax_source", "tax_listed",
            "assessed_value", "town", "hoa", "property_type", "distance_mi", "rent_per_room", "rent_low", "rent_high",
            "rent_source", "url", "source", "mls", "days_on_market", "listed", "latitude", "longitude",
            "verdict", "rent_ratio", "breakeven_ratio", "target_ratio", "rental_cash_flow", "live_in_cash_flow",
            "live_min", "live_max", "live_break_even", "rental_min", "rental_max", "rental_break_even",
            "rent_needed_per_room", "max_price_strong", "max_price_fit", "max_price_breakeven",
            "campus", "campus_state", "county", "state", "in_pg", "max_unrelated", "cap_source", "flags", "method",
            "plan_year"]
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as fh:  # BOM so Excel opens it cleanly
        w = csv.writer(fh)
        w.writerow(cols)
        for L in listings:
            f = L.get("fit") or {}
            lr, rr = f.get("live_range") or {}, f.get("rental_range") or {}
            r0 = lambda v: "" if v is None or v == "" else round(v)  # noqa: E731
            w.writerow([L["address"], L["price"], int(L["beds"]), L.get("baths") or "", L.get("sqft") or "",
                        int(L["year_built"]) if L.get("year_built") else "", r0(L.get("tax")), L.get("tax_source", ""),
                        r0(L.get("tax_listed")), r0(L.get("assessed")),
                        (PM.town_key(L.get("town")) if PM else L.get("town")) or "",
                        L["hoa"] or 0, L["property_type"], "" if L.get("distance") is None else round(L["distance"], 2),
                        r0(args.rent or L.get("rent")), r0(None if args.rent else L.get("rent_low")),
                        r0(None if args.rent else L.get("rent_high")), L.get("rent_source", ""),
                        L.get("url", ""), L["source"], L.get("mls", ""),
                        "" if L.get("days_on_market") is None else int(L["days_on_market"]),
                        L.get("listed", ""), L.get("lat") or "", L.get("lon") or "",
                        f.get("verdict", "NOT SCORED"),
                        round(f["rent_ratio"], 5) if f else "", round(f["breakeven_ratio"], 5) if f else "",
                        round(f["target_ratio"], 5) if f else "", round(f["rental_cash_flow"]) if f else "",
                        round(f["live_in_cash_flow"]) if f else "", r0(lr.get("min")), r0(lr.get("max")),
                        r0(lr.get("be")), r0(rr.get("min")), r0(rr.get("max")), r0(rr.get("be")),
                        round(f["rent_needed_per_room"]) if f else "", round(f["max_price_strong"]) if f else "",
                        round(f["max_price_fit"]) if f else "", round(f["max_price_breakeven"]) if f else "",
                        L.get("campus", ""), L.get("campus_state", ""), L.get("county", ""), L.get("state", ""),
                        {True: "yes", False: "no"}.get(L.get("in_pg"), ""), L.get("max_unrelated") or "",
                        L.get("cap_source", ""),
                        "; ".join(f.get("flags", [])), f.get("method", "student"),
                        getattr(args, "year", None) or ""])
    rates = (cfg.get("rates") if isinstance(cfg.get("rates"), str) else "custom") if cfg else "-"
    header = [f"# Houses within {args.radius:g} miles of {campus['name']}, {stamp()}",
              f"# Filters: {args.min_beds}+ beds" + (f", up to {money0(args.max_price)}" if args.max_price else "")
              + (f", built {args.built_after} or later" if getattr(args, "built_after", None) else "")
              + f", types {args.types}; rate scenario {rates}",
              "# Lines starting with # are notes; plan_model.py fittext reads the rest.", ""]
    blocks = [listing_text(L, campus, i + 1) for i, L in enumerate(listings)]
    with open(txt_path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(header) + "\n" + "\n---\n".join(blocks) + "\n")
    return csv_path, txt_path


def max_fit_text(f):
    """What goes next to the listed price: the most you can pay and still have a fit for the plan."""
    if not f:
        return ""
    if f.get("max_price_fit"):
        return f"(max fit {money0(f['max_price_fit'])})"
    return "(no fit at any price)"


def report(listings, campus, args, csv_path, txt_path):
    counts = {}
    for L in listings:
        v = L["fit"]["verdict"] if L.get("fit") else "NOT SCORED"
        counts[v] = counts.get(v, 0) + 1
    print(f"\n{len(listings)} houses within {args.radius:g} mi of {campus['name']}: "
          + ", ".join(f"{n} {v.lower()}" for v, n in sorted(counts.items(), key=lambda x: VERDICT_ORDER[x[0]])))
    for i, L in enumerate(listings[:args.top]):
        f = L.get("fit")
        dist = "?" if L.get("distance") is None else f"{L['distance']:.1f} mi"
        print(f"{i + 1:>2}. {(f['verdict'] if f else 'NOT SCORED'):<16} {money0(L['price']):>9}  {max_fit_text(f):<21} "
              f"{int(L['beds'])} bd  {dist:>7}  {L['address']}")
        if not f and L.get("campus"):
            print(f"    near {L['campus']} ({L.get('campus_state', '')}) | not scored: no rent data for this campus")
        if f:
            if L.get("in_pg") is False:
                town = f"{L.get('city') or '?'}, {L.get('state') or '?'} ({L.get('county') or 'county unknown'})"
            else:
                town = PM.town_key(L.get("town")) or "town unknown"
            if L.get("campus"):
                town = f"near {L['campus']} ({L.get('campus_state', '')}) | {town}"
            if f.get("method") == "flip":
                print(f"    {town} | resale about ${f['arv']:,.0f} (${f['ppsf']:,.0f}/sq ft x {L['sqft']:,.0f}) | "
                      f"repairs ${f['repairs']:,.0f} | all-in {f['rent_ratio'] * 100:.0f}% vs {f['target_ratio'] * 100:.0f}% target")
                print(f"    profit at asking about ${f['profit']:,.0f} | offer up to ${f['max_price_strong']:,.0f} "
                      f"(target), ${f['max_price_breakeven']:,.0f} breaks even")
                for fl in f["flags"]:
                    print(f"    ! {fl}")
                continue
            if f.get("method") in ("sober", "family"):
                live = f" | living there first {f['live_in_cash_flow']:+,.0f}/mo" if f.get("live_in") else ""
                paid = "bought in cash" if f.get("cash") else "20% down"
                if f["method"] == "sober":
                    print(f"    {town} | tax ${L['tax']:,.0f}/yr | {f['units']} beds | ratio "
                          f"{f['rent_ratio'] * 100:.2f}% vs {f['target_ratio'] * 100:.2f}% target")
                    print(f"    as a sober home {f['rental_cash_flow']:+,.0f}/mo (after the operator, utilities, "
                          f"liability insurance, {paid}){live}")
                else:
                    print(f"    {town} | tax ${L['tax']:,.0f}/yr | whole-house rent about "
                          f"${f['rent_ratio'] * f['price']:,.0f}/mo | ratio {f['rent_ratio'] * 100:.2f}% vs "
                          f"{f['target_ratio'] * 100:.2f}% target")
                    print(f"    rented to a family {f['rental_cash_flow']:+,.0f}/mo (8% manager, {paid}){live}")
                for fl in f["flags"]:
                    print(f"    ! {fl}")
                continue
            lr, rr = f["live_range"], f["rental_range"]
            print(f"    {town} | tax ${L['tax']:,.0f}/yr | rent ${L['rent']:,.0f}/room (market ${L['rent_low']:,.0f}-"
                  f"${L['rent_high']:,.0f}) | ratio {f['rent_ratio'] * 100:.2f}% vs {f['target_ratio'] * 100:.2f}% target")
            print(f"    as a rental {f['rental_cash_flow']:+,.0f}/mo, "
                  + (f"charge ${rr['min']:,.0f}-${rr['max']:,.0f}" if not rr["short"] else f"needs ${rr['be']:,.0f}/room")
                  + f" | living there {f['live_in_cash_flow']:+,.0f}/mo, "
                  + (f"charge ${lr['min']:,.0f}-${lr['max']:,.0f}" if not lr["short"] else f"needs ${lr['be']:,.0f}/room"))
            for fl in f["flags"]:
                print(f"    ! {fl}")
    if len(listings) > args.top:
        print(f"... {len(listings) - args.top} more in the files.")
    print(f"\nSaved: {csv_path}\n       {txt_path}")


# ---------------------------------------------------------------------------
# A home for yourself (search): a plain search with your own filters, no plan and no fit curve. Each house is
# judged on what it costs a month and how well it should resell, with your plan's price growth, mortgage rate
# and selling costs, and the same resale estimate the flip curve uses (nearby asking price per square foot).
# ---------------------------------------------------------------------------
PLACES = {   # built in for search --near; any other place is looked up once on OpenStreetMap and saved
    "owings mills": {"name": "Owings Mills, MD", "lat": 39.4196, "lon": -76.7803},   # USGS GNIS populated place
    "westminster": {"name": "Westminster, MD", "lat": 39.5754, "lon": -76.9958},     # downtown (Main St), Carroll County seat
}
HOME_TYPES = "Single Family,Townhouse"
RESALE_ORDER = {"GOOD": 0, "FAIR": 1, "CHECK": 2, "WEAK": 3, "NO COMPS": 4}
COMP_MILES, COMP_COUNT, COMP_NEED = 3.0, 8, 4     # similar homes: up to 8 nearest within 3 miles; 4 to rate a house
COMP_AGE = 20       # ...built within 20 years of it when both years are known (newer homes ask more per sq ft)
GAP_SHARE = 0.5     # the resale value starts halfway between the price and similar homes (condition explains some gap)
DISTRESSED = ("Foreclosure", "Short Sale")


def get_place(text, contact=None):
    """A built-in place, umd, a saved alias, 'lat,lon', or a place name looked up once on OpenStreetMap."""
    key = re.sub(r"[^a-z0-9]+", " ", text.lower()).strip()
    key = re.sub(r"\s+(md|maryland)$", "", key)
    if key in PLACES:
        return {"key": key.replace(" ", "_"), **PLACES[key]}
    return get_campus(text, contact)


def home_terms(cfg, args):
    """The loan for a home you'd live in: the plan's owner-occupied terms, its rate for the purchase year."""
    year = args.year or max(dt.date.today().year, cfg["start_year"])
    fha = bool(args.fha)
    down = args.down if args.down is not None else 100 * (cfg["fha_down"] if fha else cfg["conv_home_down"])
    down = min(max(down / 100, cfg["fha_down"] if fha else 0.0), 1.0)
    mk = PM.market(cfg, year)
    if args.rate:
        rate, rate_src = (args.rate / 100 if args.rate > 1 else args.rate), "yours"
    else:
        rate = mk["fha"] if fha else mk["home"]
        lr = cfg.get("live_rate")
        rate_src = (f"your plan's {year} rate, from Freddie Mac's {lr['date']} survey"
                    if lr and isinstance(cfg["rates"], str) else f"your plan's {year} rate")
    cash = down >= 0.999
    kind = ("cash" if cash else f"FHA, {down:.1%} down".replace(".0%", "%") if fha
            else f"{down:.1%} down".replace(".0%", "%") + (", conventional" if down < 0.2 else ""))
    return {"year": year, "fha": fha and not cash, "down": down, "rate": 0.0 if cash else rate, "cash": cash,
            "kind": kind, "rate_src": rate_src, "closing": cfg["closing_pct"]}


def home_comps(L, pool):
    """Median asking price per sq ft of the nearest similar homes: same type, +/-1 bedroom, 70-140% of the size,
    built within COMP_AGE years of it, within COMP_MILES. With too few of its age, homes of any age count (and the
    result says so). Foreclosures and short sales only count for other distressed sales."""
    if not (L.get("sqft") and L["sqft"] > 300 and L.get("lat") is not None and L.get("lon") is not None):
        return None
    distressed = L.get("listing_type") in DISTRESSED
    me, built = addr_key(L["address"]), L.get("year_built")

    def gather(same_age):
        near = []
        for C in pool:
            if addr_key(C["address"]) == me or not (C.get("sqft") and C["sqft"] > 300 and C.get("price")):
                continue
            if L.get("property_type") and C.get("property_type") != L["property_type"]:
                continue
            if L.get("beds") is not None and C.get("beds") is not None and abs(C["beds"] - L["beds"]) > 1:
                continue
            if not 0.7 <= C["sqft"] / L["sqft"] <= 1.4 or (not distressed and C.get("listing_type") in DISTRESSED):
                continue
            if same_age and built and C.get("year_built") and abs(C["year_built"] - built) > COMP_AGE:
                continue
            d = miles_between(L["lat"], L["lon"], C["lat"], C["lon"])
            if d <= COMP_MILES:
                near.append((d, C["price"] / C["sqft"]))
        near.sort()
        return near[:COMP_COUNT]
    near, any_age = gather(True), False
    if len(near) < COMP_NEED and built:
        near, any_age = gather(False), True
    if len(near) < COMP_NEED:
        return {"n": len(near)}
    v = sorted(x for _, x in near)
    mid = len(v) // 2
    return {"n": len(v), "ppsf": v[mid] if len(v) % 2 else (v[mid - 1] + v[mid]) / 2, "miles": near[-1][0],
            "any_age": any_age}


def home_score(L, cfg, t, pool, sell_in):
    """Monthly cost, cash to close, and resale: what you'd walk away with after selling, and when that first
    covers the cash you put in. Monthly payments count as what it costs to live there."""
    p = L["price"]
    c = home_comps(L, pool)
    est = c["ppsf"] * L["sqft"] if c and c.get("ppsf") else None
    vs = p / est - 1 if est else None        # the price against similar homes: -0.10 = 10% under them
    grade = ("NO COMPS" if vs is None else "CHECK" if vs <= -0.3 else "GOOD" if vs <= -0.05
             else "WEAK" if vs >= 0.05 else "FAIR")
    # resale starts halfway between the price and similar homes; a house far under them gets no credit for it,
    # since a gap that big is usually condition
    start = p + GAP_SHARE * (est - p) if est and grade != "CHECK" else p
    base = p * (1 - t["down"])
    loan = 0.0 if t["cash"] else base * (1 + cfg["fha_upfront_mip"]) if t["fha"] else base
    pay = PM.pmt(loan, t["rate"], 12 * cfg["loan_years"])
    mi = (0.0 if t["cash"] else base * cfg["fha_annual_mip"] / 12 if t["fha"]
          else base * cfg["conv_pmi"] / 12 if t["down"] < 0.2 else 0.0)
    ins = (cfg["ins_home_fixed"] if cfg["ins_home_fixed"] is not None else p * cfg["ins_home_pct"]) / 12
    monthly = pay + mi + (L.get("tax") or 0) / 12 + ins + (L.get("hoa") or 0)
    cash_in = p * t["down"] + p * cfg["closing_pct"] + cfg["inspection"]
    m, g, sell = t["rate"] / 12, cfg["price_growth"], cfg["flip_sell_costs"]

    def owed(n):
        k = 12 * n
        if loan <= 0:
            return 0.0
        if m == 0:
            return max(0.0, loan - pay * k)
        return max(0.0, loan * (1 + m) ** k - pay * ((1 + m) ** k - 1) / m)

    def walk(n):
        return start * (1 + g) ** n * (1 - sell) - owed(n)
    even = next((n for n in range(0, 31) if walk(n) >= cash_in), None)
    flags = []
    if grade == "CHECK":
        flags.append("priced 30%+ under similar homes: expect major work, or check the sq ft and the location "
                     "(the resale numbers give it no credit for the gap)")
    elif vs is not None and vs >= 0.3:
        flags.append("priced 30%+ over similar homes: check what makes it different (lot, condition, location)")
    if not L.get("sqft"):
        flags.append("no square footage listed, so it can't be compared with similar homes")
    elif c is not None and not c.get("ppsf"):
        flags.append(f"only {c['n']} similar home{'' if c['n'] == 1 else 's'} nearby in this search, too few to rate "
                     f"its resale")
    elif c and c.get("any_age"):
        flags.append(f"few similar homes nearby were built within {COMP_AGE} years of it, so it's compared with homes "
                     f"of any age (newer homes usually ask more per sq ft)")
    lt = L.get("listing_type")
    if lt == "Foreclosure":
        flags.append("foreclosure: usually sold as-is, so get an inspection and price in repairs")
    elif lt == "Short Sale":
        flags.append("short sale: the seller's lender has to approve your offer, which can take months")
    elif lt == "New Construction":
        flags.append("new construction: compare with the builder's other homes; there's no resale history yet")
    if L.get("hoa"):
        flags.append(f"HOA ${L['hoa']:,.0f}/mo is in the monthly cost (a future buyer pays it too)")
    if L.get("tax_rough"):
        flags.append("property tax is a rough statewide estimate")
    L["home"] = {"grade": grade, "vs": vs, "est": est, "comps": c or {"n": 0}, "start": start,
                 "monthly": monthly, "pay": pay, "mi": mi, "ins": ins, "cash_in": cash_in, "loan": loan,
                 "even": even, "walk": {n: walk(n) for n in sorted({sell_in, 5, 10})}, "sell_in": sell_in,
                 "flags": flags}


def zillow_link(address):
    """A link that opens the address on Zillow, for the photos (opened by you; the tool never reads Zillow)."""
    return "https://www.zillow.com/homes/" + urllib.parse.quote(re.sub(r"\s+", "-", address.strip()), safe=",-") + "_rb/"


def about(v):
    """A projection, so to the nearest $1,000."""
    return money0(None if v is None else round(v, -3))


def walk_text(v):
    return f"walk away with about {about(v)}" if v >= 0 else f"you'd owe about {about(-v)} more than the sale brings"


def market_line(L):
    if L.get("market_days") is None:
        return ""
    t = f"{L['market_days']:,} day{'' if L['market_days'] == 1 else 's'} listed"
    fp = L.get("first_price")
    if L.get("price_cuts") and fp and fp > L["price"]:
        cut = L["price"] / fp - 1
        t += f", cut {L['price_cuts']}x from {money0(fp)}" + (f" ({cut:+.0%})" if cut <= -0.005 else "")
    return t


def facts(L):
    bits = [f"{int(L['beds'])} bd"]
    if L.get("baths"):
        bits.append(f"{L['baths']:g} ba")
    if L.get("sqft"):
        bits.append(f"{L['sqft']:,.0f} sq ft")
    if L.get("year_built"):
        bits.append(f"built {int(L['year_built'])}")
    return " ".join(bits)


def resale_text(h):
    c = h["comps"]
    if h["est"] is None:
        return "resale not rated: too few similar homes nearby"
    if abs(h["vs"]) < 0.005:
        return f"in line with {c['n']} similar homes nearby (${c['ppsf']:,.0f}/sq ft)"
    return f"{abs(h['vs']):.0%} {'under' if h['vs'] < 0 else 'over'} {c['n']} similar homes nearby (${c['ppsf']:,.0f}/sq ft)"


def even_text(n):
    if n is None:
        return "doesn't cover what you put in within 30 years"
    return ("covers what you put in right away, if it's in typical shape" if n == 0
            else f"covers what you put in after {n} yr" + ("s" if n > 1 else ""))


def home_block(L, place, rank, t):
    h = L["home"]
    p = L["price"]
    lines = [f"# {rank}. {h['grade']}" + (f" resale: {resale_text(h)}" if h["vs"] is not None else ": resale not rated"),
             L["address"] or "(no address)",
             f"Price: {money0(p)} | " + facts(L) + (f" | {L['property_type']}" if L.get("property_type") else "")
             + (f" | {L['listing_type']}" if L.get("listing_type") and L["listing_type"] != "Standard" else ""),
             (f"Price per sq ft: ${p / L['sqft']:,.0f}" if L.get("sqft") else "Price per sq ft: no sq ft listed")
             + (f" | lot {L['lot_sqft']:,.0f} sq ft" if L.get("lot_sqft") else ""),
             f"Distance: {L['distance']:.1f} miles from {place['name']}" if L.get("distance") is not None else "Distance: unknown",
             f"HOA: ${L.get('hoa') or 0:,.0f}/mo",
             (f"Property tax: ${L['tax']:,.0f}/yr ({L.get('tax_source', '')})" if L.get("tax") is not None
              else "Property tax: not estimated"),
             f"Monthly: about ${h['monthly']:,.0f} (loan ${h['pay']:,.0f} + mortgage insurance ${h['mi']:,.0f} + tax "
             f"${(L.get('tax') or 0) / 12:,.0f} + insurance ${h['ins']:,.0f} + HOA ${L.get('hoa') or 0:,.0f}), {t['kind']}"
             + ("" if t["cash"] else f" at {t['rate']:.2%}"),
             f"Cash to close: about ${h['cash_in']:,.0f} (down payment, {t['closing']:.0%} closing costs, inspection)"]
    if h["est"] is not None:
        c = h["comps"]
        lines.append(f"Similar homes: {c['n']} within {c['miles']:.1f} mi ask ${c['ppsf']:,.0f}/sq ft, about "
                     f"{about(h['est'])} for this size")
    else:
        lines.append(f"Similar homes: {resale_text(h)}")
    for n, v in h["walk"].items():
        lines.append(f"Sell after {n} years ({t['year'] + n}): {walk_text(v)} after selling costs and paying off the loan")
    lines.append(f"Break-even: {even_text(h['even'])} (you put in {money0(h['cash_in'])})")
    mt = market_line(L)
    meta = [x for x in (mt and f"On the market: {mt}" + (f" (since {L['market_since']})" if L.get("market_since") else ""),
                        f"MLS {L['mls']}" if L.get("mls") else "", f"Source: {L['source']}") if x]
    lines.append(" | ".join(meta))
    lines.append(f"Photos: {zillow_link(L['address'])}")
    for fl in h["flags"]:
        lines.append(f"# ! {fl}")
    return "\n".join(lines)


def home_sort(listings, how):
    if how == "price":
        key = lambda L: L["price"]  # noqa: E731
    elif how == "newest":
        key = lambda L: (L.get("market_days") is None, L.get("market_days") or 0)  # noqa: E731
    elif how == "size":
        key = lambda L: -(L.get("sqft") or 0)  # noqa: E731
    elif how == "distance":
        key = lambda L: (L.get("distance") is None, L.get("distance") or 0)  # noqa: E731
    else:   # resale: GOOD first, the biggest discount first, then price
        key = lambda L: (RESALE_ORDER[L["home"]["grade"]], L["home"]["vs"] if L["home"]["vs"] is not None else 0,  # noqa: E731
                         L["price"])
    listings.sort(key=key)
    return listings


def write_homes(listings, place, args, cfg, t):
    base = args.out or data_path(f"homes_{place['key']}_{stamp()}")
    for k in range(2, 50):  # a file open in Excel can't be overwritten: save under the next free name
        try:
            for ext in (".csv", ".txt"):
                if os.path.exists(base + ext):
                    open(base + ext, "a").close()
            break
        except PermissionError:
            print(f"  ! {os.path.basename(base)}.csv is open in another program; saving as a new file instead.")
            base = re.sub(r"_\d+$", "", base) + f"_{k}" if k > 2 else base + "_2"
    csv_path, txt_path = base + ".csv", base + ".txt"
    n = args.sell_in
    cols = ["resale", "address", "price", "beds", "baths", "sqft", "price_per_sqft", "year_built", "lot_sqft",
            "property_type", "listing_type", "hoa", "tax", "tax_source", "distance_mi", "monthly_cost", "cash_to_close",
            "similar_homes", "similar_price_per_sqft", "value_from_similar", "vs_similar_pct", f"walk_away_{n}y",
            "walk_away_10y" if n != 10 else "walk_away_5y", "break_even_years", "days_listed", "listed_since",
            "first_price", "price_cuts", "photos", "mls", "city", "county", "state", "latitude", "longitude"]
    other = 10 if n != 10 else 5
    r0 = lambda v: "" if v is None or v == "" else round(v)  # noqa: E731
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as fh:  # BOM so Excel opens it cleanly
        w = csv.writer(fh)
        w.writerow(cols)
        for L in listings:
            h, c = L["home"], L["home"]["comps"]
            w.writerow([h["grade"], L["address"], round(L["price"]), int(L["beds"]), L.get("baths") or "",
                        r0(L.get("sqft")), r0(L["price"] / L["sqft"]) if L.get("sqft") else "",
                        int(L["year_built"]) if L.get("year_built") else "", r0(L.get("lot_sqft")),
                        L.get("property_type", ""), L.get("listing_type", ""), L.get("hoa") or 0, r0(L.get("tax")),
                        L.get("tax_source", ""), "" if L.get("distance") is None else round(L["distance"], 2),
                        round(h["monthly"]), round(h["cash_in"]), c.get("n", 0), r0(c.get("ppsf")), r0(h["est"]),
                        "" if h["vs"] is None else round(100 * h["vs"], 1), round(h["walk"][n]),
                        round(h["walk"][other]), "" if h["even"] is None else h["even"],
                        "" if L.get("market_days") is None else L["market_days"], L.get("market_since", ""),
                        r0(L.get("first_price")), L.get("price_cuts") or 0, zillow_link(L["address"]),
                        L.get("mls", ""), L.get("city", ""), L.get("county", ""), L.get("state", ""),
                        L.get("lat") or "", L.get("lon") or ""])
    header = [f"# Homes within {args.radius:g} miles of {place['name']}, {stamp()}",
              f"# Filters: {bed_range(args)}" + (f", from {money0(args.min_price)}" if args.min_price else "")
              + (f", up to {money0(args.max_price)}" if args.max_price else "")
              + (f", built {args.built_after} or later" if args.built_after else "") + f", types {args.types}",
              f"# Paying: {t['kind']}" + ("" if t["cash"] else f" at {t['rate']:.2%} ({t['rate_src']})")
              + f"; closing costs {cfg['closing_pct']:.0%}; insurance {cfg['ins_home_pct']:.2%} of the price a year",
              f"# Resale: similar homes are the same type, +/-1 bedroom, 70-140% of the size, built within {COMP_AGE} years of "
              f"it and within {COMP_MILES:g} mi. Value starts halfway between the price and their asking price per sq ft, grows "
              f"{cfg['price_growth']:.0%} a year (your plan) and sells with {cfg['flip_sell_costs']:.0%} costs (your "
              f"plan's flips). Similar homes are asking prices, not sales: get sold comps from an agent before you offer.",
              ""]
    blocks = [home_block(L, place, i + 1, t) for i, L in enumerate(listings)]
    with open(txt_path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(header) + "\n" + "\n---\n".join(blocks) + "\n")
    return csv_path, txt_path


def bed_range(args):
    lo, hi = args.min_beds or 0, args.max_beds
    if hi and lo == hi:
        return f"{lo} bd"
    if hi:
        return f"{lo}-{hi} bd" if lo else f"up to {hi} bd"
    return f"{lo}+ bd" if lo else "any bedrooms"


def run_home_search(args):
    """search: houses near a place with your own filters, judged for living there and reselling later."""
    if not PM:
        sys.exit("search needs plan_model.py next to this script (for the mortgage rate and your plan's growth).")
    overrides = {}
    for item in args.set:
        k, _, v = item.partition("=")
        try:
            overrides[k] = json.loads(v)
        except ValueError:
            overrides[k] = v
    cfg = PM.load_cfg(args.config, args.rates, overrides)
    for line in PM.prepare(cfg, HERE, live=not args.no_live):
        if line.startswith("Mortgage rate"):
            print(line)
    t = home_terms(cfg, args)
    place = get_place(args.near, args.contact)
    if args.from_cache:
        saved = load_json(args.from_cache, [])
        raw = saved.get("items", []) if isinstance(saved, dict) else saved
        print(f"Using saved search {args.from_cache} ({len(raw)} listings, no request made)")
    else:
        # one request, fetched a little wider than your filters so each house has similar homes to compare with
        wide = argparse.Namespace(**vars(args))
        wide.min_price = args.min_price * 0.7 if args.min_price else None
        wide.max_price = args.max_price * 1.3 if args.max_price else None
        wide.min_beds = max(0, (args.min_beds or 0) - 1)
        wide.max_beds = args.max_beds + 1 if args.max_beds else None
        wide.min_baths = None
        if not confirm_spend(args, 1, [f"1 for the search: {args.radius:g} mi around {place['name']} (fetched a little "
                                       f"wider than your filters, so each house has similar homes to compare with)"]):
            return
        raw = rentcast_search(wide, place)
    pool, seen = [], set()
    for it in raw:
        C = from_rentcast(it)
        k = addr_key(C["address"])
        if (k in seen or C.get("price") is None or C.get("lat") is None or C.get("lon") is None
                or (C.get("status") and C["status"].lower() not in ("active", "for sale", "coming soon", "active under contract"))):
            continue
        seen.add(k)
        pool.append(C)
    args.quiet_filters = True
    kept = prepare([dict(C) for C in pool], place, args)
    for L in kept:
        price_house(L, cfg)
        home_score(L, cfg, t, pool, args.sell_in)
    home_sort(kept, args.sort)
    csv_path, txt_path = write_homes(kept, place, args, cfg, t)
    home_report(kept, place, args, cfg, t, len(pool), csv_path, txt_path)


def home_report(listings, place, args, cfg, t, pool_n, csv_path, txt_path):
    counts = {}
    for L in listings:
        counts[L["home"]["grade"]] = counts.get(L["home"]["grade"], 0) + 1
    filt = bed_range(args) + (f", {args.min_baths:g}+ ba" if args.min_baths else "") + (
        f", built {args.built_after} or later" if args.built_after else "") + (
        f", {money0(args.min_price)} to {money0(args.max_price)}" if args.min_price and args.max_price
        else f", up to {money0(args.max_price)}" if args.max_price else f", from {money0(args.min_price)}" if args.min_price
        else ", any price")
    print(f"\nPaying: {t['kind']}" + ("" if t["cash"] else f" at {t['rate']:.2%} ({t['rate_src']})")
          + f"; tax at the local rate; insurance {cfg['ins_home_pct']:.2%} of the price a year.")
    print(f"Resale: compared with similar homes nearby (same type, +/-1 bedroom, 70-140% of the size, built within "
          f"{COMP_AGE} years of it, within {COMP_MILES:g} mi), growing {cfg['price_growth']:.0%} a year and selling with {cfg['flip_sell_costs']:.0%} costs, as your plan does. "
          f"GOOD = priced 5-30% under them, FAIR = within 5%, WEAK = 5%+ over, CHECK = 30%+ under (likely needs work).")
    words = {"GOOD": "good", "FAIR": "fair", "CHECK": "far under (check why)", "WEAK": "weak", "NO COMPS": "not rated"}
    print(f"\n{len(listings)} homes within {args.radius:g} mi of {place['name']} ({filt}, "
          f"{args.types.replace(',', ', ')})." + (" Resale: " + ", ".join(
              f"{n} {words[g]}" for g, n in sorted(counts.items(), key=lambda x: RESALE_ORDER[x[0]])) + "."
              if listings else ""))
    d, parts = getattr(args, "dropped", {}) or {}, []
    if args.built_after:
        old, unknown = d.get(f"built before {args.built_after}", 0), d.get("no year built listed", 0)
        if old:
            parts.append(f"{old} built before {args.built_after}")
        if unknown:
            parts.append(f"{unknown} with no year built listed")
    few = d.get(f"fewer than {args.min_baths:g} baths", 0) if args.min_baths else 0
    if few:
        parts.append(("then " if parts else "") + f"{few} {'more ' if parts else ''}with fewer than {args.min_baths:g} baths")
    if parts:
        print("Left out " + ", ".join(parts) + ".")
    if not listings:
        print("Nothing matches. Loosen the filter that left out the most: a lower --min-baths, an earlier "
              "--built-after, a higher --max-price, a bigger --radius, or more --types.")
    for i, L in enumerate(listings[:args.top]):
        h = L["home"]
        dist = "?" if L.get("distance") is None else f"{L['distance']:.1f} mi"
        print(f"{i + 1:>2}. {h['grade']:<8} {money0(L['price']):>9}  {facts(L):<36} {dist:>6}  {L['address']}")
        ppsf = f"${L['price'] / L['sqft']:,.0f}/sq ft, " if L.get("sqft") else ""
        print(f"    {ppsf}{resale_text(h)} | about ${h['monthly']:,.0f}/mo | "
              f"${h['cash_in']:,.0f} to close")
        mt = market_line(L)
        print(f"    sell after {h['sell_in']} yrs: {walk_text(h['walk'][h['sell_in']])} | "
              f"{even_text(h['even'])}" + (f" | {mt}" if mt else ""))
        print(f"    photos: {zillow_link(L['address'])}")
        for fl in h["flags"]:
            print(f"    ! {fl}")
    if len(listings) > args.top:
        print(f"... {len(listings) - args.top} more in the files.")
    print(f"\nSaved: {csv_path}\n       {txt_path}")
    if not args.from_cache:
        print("To re-sort or change the filters for free, add --from-cache with the file saved above (cache\\rentcast_...).")


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------
def add_search_args(p):
    p.add_argument("--campus", default="umd", help="umd, a saved alias, a campus name, or 'lat,lon'")
    p.add_argument("--radius", type=float, default=3.0, help="miles from campus (RentCast max 100)")
    p.add_argument("--min-beds", type=int, default=None, help="default: the plan's bedrooms (5)")
    p.add_argument("--max-beds", type=int, default=None)
    p.add_argument("--min-price", type=float, default=None)
    p.add_argument("--max-price", type=float, default=None, help="default: none")
    p.add_argument("--built-after", type=int, metavar="YEAR", help="only houses built in YEAR or later")
    p.add_argument("--types", default="Single Family", help="comma list: Single Family,Townhouse,Condo,Multi-Family")
    p.add_argument("--rent", type=float, help="force one rent per room instead of the market estimate")
    p.add_argument("--year", type=int, help="score with this year's rates (default: the plan's first year)")
    p.add_argument("--top", type=int, default=15, help="how many to print")
    p.add_argument("--out", help="output path without extension")
    p.add_argument("--no-geocode", action="store_true", help="don't look up coordinates or towns")
    p.add_argument("--contact", help="your email, sent to OpenStreetMap when looking up a new campus")
    p.add_argument("--config")
    p.add_argument("--rates", choices=["falling", "flat", "rising", "old"])
    p.add_argument("--set", action="append", default=[], metavar="KEY=VALUE")
    p.add_argument("--no-live", action="store_true", help="don't look up this week's mortgage rate")


def add_region_args(p):
    p.add_argument("--states", default="MD,DC,DE,PA,VA,WV", help="region search: states to include")
    p.add_argument("--within", type=float, default=200.0, help="region search: miles from --from")
    p.add_argument("--from", dest="origin", default="baltimore county",
                   help="region search: 'baltimore county' (Towson), 'umd', or 'lat,lon'")
    p.add_argument("--min-students", type=int, default=5000, choices=[0, 1000, 5000, 10000, 20000],
                   help="region search: smallest campus by enrollment")
    p.add_argument("--only", help="region search: only campuses whose names contain these, comma separated")
    p.add_argument("--residential", action="store_true",
                   help="region search: only campuses where most students live on or near campus")
    p.add_argument("--cluster-miles", type=float, default=15.0,
                   help="region search: campuses this close share one search area")
    p.add_argument("--refresh-campuses", action="store_true", help="download the campus list again")


def add_rentcast_args(p):
    p.add_argument("--key", help="RentCast API key (default: the RENTCAST_API_KEY environment variable)")
    p.add_argument("--max-calls", type=int, default=DEFAULT_CALL_CAP, help="RentCast request cap per 31 days")
    p.add_argument("-y", "--yes", action="store_true", help="don't ask before using points")


def plan_cfg(args):
    if not PM:
        return {}
    overrides = {}
    for item in args.set:
        k, _, v = item.partition("=")
        try:
            overrides[k] = json.loads(v)
        except ValueError:
            overrides[k] = v
    cfg = PM.load_cfg(args.config, args.rates, overrides)
    for line in PM.prepare(cfg, HERE, live=not getattr(args, "no_live", False)):
        print(line)
    return cfg


def find_setup(args, cfg):
    """find: the year picks the method (or --method does), the method picks the curve, and the curve sets the
    search's price cap and defaults."""
    method = args.method or PM.method_for_year(cfg, args.year)
    if args.method:
        cfg["method_schedule"] = [[args.year, args.year, method]]
    args.method_resolved = method
    region = args.campus.strip().lower() in ("region", "all", "colleges")
    if args.radius is None:
        args.radius = 3.0 if (method == "student" or region) else 8.0
    if args.min_beds is None:
        args.min_beds = int(cfg.get("beds", 5)) if method in ("student", "sober") else 3
    if method != "student":
        args.no_rent_fit = True     # only student searches refresh the shared rent fit (rents mode does it otherwise)
    print(f"Plan year {args.year}: judging houses as {METHOD_LABEL[method]}.")
    if method == "flip":
        print(f"  Curve: offer up to {cfg['flip_target_ratio']:.0%} of the resale price, minus repairs "
              f"({args.repairs_pct:g}% of resale). Resale is estimated from this search's price per square foot.")
    else:
        price = cfg["price0"]
        beds = max(args.min_beds, int(cfg.get("beds", 5)))
        typ = PM.fit_listing(cfg, price, beds, None, None, 0.0, args.year,
                             0.5 if method == "student" else None)
        unit = {"student": "rooms' rent", "family": "whole-house rent", "sober": "beds' rent"}[method]
        print(f"  Curve: monthly {unit} / price of {typ['breakeven_ratio'] * 100:.2f}% breaks even, "
              f"{typ['min_ratio'] * 100:.2f}% is a fit, {typ['target_ratio'] * 100:.2f}% a strong fit "
              f"(today's rents and costs, {args.year}'s {typ['rate_rental'] * 100:.2f}% rental rate).")
        if args.max_price is None and typ.get("cash"):
            print("  No price cap: a house bought in cash has no mortgage to cover, so price alone doesn't rule it out.")
        elif args.max_price is None:
            cap = typ["max_price_breakeven"]
            if cap > 0:
                args.max_price = float(math.ceil(cap / 5000.0) * 5000)
                print(f"  Searching up to {money0(args.max_price)}: above that a typical {beds}-bed house "
                      f"can't break even this way.")
    if method != "flip":
        cy = cfg.get("cash_years") or (0, -1)
        if cy[0] <= args.year <= cy[1]:
            print(f"  {args.year} is a cash year in your plan: the curve has no mortgage.")
        elif args.year < cfg["start_year"] + cfg["live_in_years"]:
            print(f"  {args.year} is a live-in year: you move in first, then it becomes {METHOD_LABEL[method]}.")
    if method == "family":
        print(f"  Family rent is estimated as {cfg['family_rent_share']:.0%} of the rooms' rent near campus; --lookup swaps in "
              f"RentCast's estimate for each house.")
    if method == "sober":
        print(f"  Bed rent assumed at ${cfg['sober_bed_rent']:,.0f}/bed a month (a shared room in Maryland); "
              f"check what sober homes near the house charge.")
    a, b = cfg.get("flip_years") or (0, -1)
    if method != "flip" and a <= args.year <= b:
        print(f"  {args.year} is also a flipping year in your plan: run it again with --method flip to look for flips.")
    if method == "sober":
        print("  Sober homes need the county's OK for more than 5 unrelated residents; confirm before you offer.")


def main(argv=None):
    p = argparse.ArgumentParser(description="Find houses near a campus and score them with plan_model.py")
    sub = p.add_subparsers(dest="cmd", required=True)
    rc = sub.add_parser("rentcast", help="search RentCast's listings API")
    add_search_args(rc)
    add_rentcast_args(rc)
    rc.add_argument("--days-old", type=int, help="only listings at most this many days old")
    rc.add_argument("--lookup", "--lookup-tax", dest="lookup", type=int, default=0,
                    help="look up the county record and a rent estimate for the best N (2 requests each)")
    rc.add_argument("--from-cache", help="reuse a saved RentCast response instead of making a request")
    rc.add_argument("--no-rent-fit", action="store_true", help="don't refresh the local rent fit")
    add_region_args(rc)
    fd = sub.add_parser("find", help="the simple way: houses that fit your plan's curve for one year")
    add_search_args(fd)
    add_rentcast_args(fd)
    fd.add_argument("--method", choices=["student", "family", "sober", "flip"],
                    help="default: the method your plan uses that year (plan_model.py's method_schedule)")
    fd.add_argument("--show", choices=["fits", "all"], default="fits", help="fits (default) or every house")
    fd.add_argument("--repairs-pct", type=float, default=20.0, help="flips: repairs as a percent of resale")
    fd.add_argument("--days-old", type=int, help="only listings at most this many days old")
    fd.add_argument("--lookup", dest="lookup", type=int, default=0,
                    help="look up the county record and a rent estimate for the best N (2 requests each)")
    fd.add_argument("--from-cache", help="reuse a saved RentCast response instead of making a request")
    fd.add_argument("--no-rent-fit", action="store_true", help="don't refresh the local rent fit")
    add_region_args(fd)
    fd.set_defaults(radius=None)
    hs = sub.add_parser("search", help="a home for yourself: your own filters, no plan curve (1 request)")
    hs.add_argument("--near", default="owings mills",
                    help="a place ('owings mills', 'westminster', 'Towson, MD', a saved alias, umd) or 'lat,lon'; default Owings Mills")
    hs.add_argument("--radius", type=float, default=5.0, help="miles from the place (default 5)")
    hs.add_argument("--min-price", type=float)
    hs.add_argument("--max-price", type=float)
    hs.add_argument("--min-beds", type=int, default=0)
    hs.add_argument("--max-beds", type=int)
    hs.add_argument("--min-baths", type=float)
    hs.add_argument("--built-after", type=int, metavar="YEAR", help="only houses built in YEAR or later")
    hs.add_argument("--types", default=HOME_TYPES, help="comma list: Single Family,Townhouse,Condo,Multi-Family")
    hs.add_argument("--days-old", type=int, help="only listings at most this many days old")
    hs.add_argument("--down", type=float, help="down payment, percent of the price (default 5; 100 = cash)")
    hs.add_argument("--fha", action="store_true", help="an FHA loan: 3.5%% down, mortgage insurance for the loan's life")
    hs.add_argument("--rate", type=float, help="mortgage rate in percent (default: your plan's rate for the year)")
    hs.add_argument("--year", type=int, help="the year you'd buy, for the plan's rate (default: this year, 2027 at the earliest)")
    hs.add_argument("--sell-in", type=int, default=5, help="years until you might sell, for the resale numbers")
    hs.add_argument("--sort", choices=["resale", "price", "newest", "size", "distance"], default="resale")
    hs.add_argument("--top", type=int, default=15, help="how many to print")
    hs.add_argument("--out", help="output path without extension")
    hs.add_argument("--from-cache", help="reuse a saved search (cache\\rentcast_*.json or cache\\region_*.json): free")
    hs.add_argument("--no-geocode", action="store_true", help="don't look up towns for houses missing a county")
    hs.add_argument("--contact", help="your email, sent to OpenStreetMap when looking up a new place")
    hs.add_argument("--config")
    hs.add_argument("--rates", choices=["falling", "flat", "rising", "old"])
    hs.add_argument("--set", action="append", default=[], metavar="KEY=VALUE")
    hs.add_argument("--no-live", action="store_true", help="don't look up this week's mortgage rate")
    add_rentcast_args(hs)
    rn = sub.add_parser("rents", help="fit local rent per room from RentCast rental listings (2 requests)")
    rn.add_argument("--campus", default="umd")
    rn.add_argument("--radius", type=float, default=3.0)
    rn.add_argument("--contact")
    rn.add_argument("--from-cache", help="refit from a saved rentals_*.json instead of making requests")
    add_rentcast_args(rn)
    rf = sub.add_parser("redfin", help="read a Redfin 'Download All' CSV")
    rf.add_argument("path")
    add_search_args(rf)
    tx = sub.add_parser("text", help="read pasted listing text")
    tx.add_argument("path")
    add_search_args(tx)
    cp = sub.add_parser("campus", help="look up a campus on OpenStreetMap and save it")
    cp.add_argument("name")
    cp.add_argument("--alias")
    cp.add_argument("--contact")
    cl = sub.add_parser("campuses", help="list the campuses a region search covers (no points)")
    add_region_args(cl)
    cl.add_argument("--radius", type=float, default=3.0, help="miles from each campus")
    us = sub.add_parser("usage", help="points (RentCast requests) left, and what each command costs")
    us.add_argument("--set-used", type=int, help="match RentCast's dashboard: points used so far this period")
    us.add_argument("--reset-day", type=int, help="day of the month your RentCast plan resets (from the dashboard)")
    args = p.parse_args(argv)

    if args.cmd == "usage":
        state = usage_state()
        if args.reset_day is not None:
            if not 1 <= args.reset_day <= 31:
                sys.exit("--reset-day must be a day of the month, 1 to 31")
            state["reset_day"] = args.reset_day
            print(f"Saved: your RentCast points reset on day {args.reset_day} of each month.")
        if args.set_used is not None:
            state["synced"] = {"at": time.time(), "used": max(0, args.set_used)}
            print(f"Saved: {args.set_used} points used so far this period, as RentCast's dashboard shows.")
        if args.reset_day is not None or args.set_used is not None:
            save_json(data_path("rentcast_usage.json"), state)
        print(usage_report(state))
        return
    if args.cmd == "campuses":
        try:
            show_campuses(args)
        except LookupError as e:
            sys.exit(f"Stopped: {e}")
        return
    if args.cmd == "campus":
        c = lookup_campus(args.name, args.contact)
        alias = (args.alias or re.sub(r"[^a-z0-9]+", "_", args.name.lower()).strip("_")[:30])
        saved = load_json(data_path("campuses.json"), {})
        saved[alias] = c
        save_json(data_path("campuses.json"), saved)
        print(f"Saved '{alias}': {c['name']} at {c['lat']:.5f}, {c['lon']:.5f}. Use --campus {alias}")
        return
    try:
        if args.cmd == "search":
            run_home_search(args)
            return
        if args.cmd == "rents":
            campus = get_campus(args.campus, args.contact)
            if args.from_cache:
                fit = fit_rents(load_json(args.from_cache, []), campus, args.radius)
                if fit:
                    save_json(data_path("rent_fit.json"), fit)
                    print(f"Refit from {args.from_cache}: {fit['n']} rentals; saved rent_fit.json")
            elif confirm_spend(args, 2, [f"2 for house rentals within {args.radius:g} mi of campus "
                                         f"(this year's listings and last year's)"]):
                run_rent_fit(args, campus)
            return
        cfg = plan_cfg(args)
        if args.cmd == "find":
            if not PM:
                sys.exit("find needs plan_model.py next to this script.")
            if not args.year:
                sys.exit("Pick a year from your plan's table, for example: py listing_finder.py find --year 2029")
            find_setup(args, cfg)
            args.cmd = "rentcast"
        if args.min_beds is None:
            args.min_beds = cfg.get("beds", 5) if cfg else 5
        if not PM:
            print("! plan_model.py not found next to this script: houses will be listed but not scored.")
        if args.cmd == "rentcast" and args.campus.strip().lower() in ("region", "all", "colleges"):
            run_region(args, cfg)
            return
        campus = get_campus(args.campus, args.contact)
        approved = False
        if args.cmd == "rentcast":
            refit = not args.from_cache and not args.no_rent_fit and PM and rent_fit_is_stale()
            if not args.from_cache:
                parts = []
                if refit:
                    parts.append("2 to refresh local rents first (your rent fit is missing or over 30 days old)")
                parts.append(f"1 for the search ({args.radius:g} mi"
                             + (f", up to {money0(args.max_price)}" if args.max_price else "") + ")")
                if args.lookup:
                    parts.append(f"up to {2 * args.lookup} for the closer look at the best {args.lookup} "
                                 f"(2 each; houses looked up in the last {LOOKUP_MAX_AGE} days are free)")
                cost = (2 if refit else 0) + 1 + 2 * args.lookup
                if not confirm_spend(args, cost, parts, exact=not args.lookup):
                    return
                approved = True
            if refit:
                print("Refreshing the local rent fit first (it's missing or over 30 days old)...")
                if run_rent_fit(args, campus):
                    for line in PM.prepare(cfg, HERE, live=False)[:1]:
                        print(line)
            if args.from_cache:
                raw = load_json(args.from_cache, [])
                print(f"Using saved response {args.from_cache} ({len(raw)} listings, no request made)")
            else:
                raw = rentcast_search(args, campus)
            listings = [from_rentcast(x) for x in raw]
        elif args.cmd == "redfin":
            listings = from_redfin_file(args.path)
        else:
            listings = from_text_file(args.path)
        kept = prepare(listings, campus, args)
        score(kept, cfg, args)
        if args.cmd == "rentcast" and args.lookup:
            lookups(kept, cfg, args, approved)
        kept = only_fits(kept, args)
        csv_path, txt_path = write_outputs(kept, campus, args, cfg)
        report(kept, campus, args, csv_path, txt_path)
    except (FetchError, BudgetError, LookupError) as e:
        sys.exit(f"Stopped: {e}")


if __name__ == "__main__":
    try:
        main()
    except BrokenPipeError:
        pass
