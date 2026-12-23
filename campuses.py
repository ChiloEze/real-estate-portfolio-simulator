"""College campuses for listing_finder.py's region search.

Where each campus is and how big it is come from the U.S. Department of Education's IPEDS directory
(public data, downloaded once and kept in campuses_ipeds.json). If that download fails, a built-in list
of about 80 large campuses in Maryland and its neighbors is used instead (locations approximate).

    py listing_finder.py campuses                      # campuses within 200 miles of Baltimore County
    py listing_finder.py campuses --states MD,PA --min-students 10000
"""
import csv
import datetime as dt
import io
import json
import math
import os
import re
import urllib.error
import urllib.request
import zipfile

IPEDS_URL = "https://nces.ed.gov/ipeds/datacenter/data/HD{year}.zip"
CACHE_NAME = "campuses_ipeds.json"
CACHE_MAX_AGE = 365                 # days; the directory changes slowly
STATES_DEFAULT = "MD,DC,DE,PA,VA,WV"   # Maryland and its neighbors
ORIGINS = {
    "baltimore county": ("Towson, MD (Baltimore County's seat)", 39.4015, -76.6019),
    "umd": ("University of Maryland, College Park", 38.9880, -76.9450),
}
# IPEDS enrollment size categories (INSTSIZE): code -> smallest enrollment in it
SIZE_FLOOR = {1: 0, 2: 1000, 3: 5000, 4: 10000, 5: 20000}
SIZE_LABEL = {1: "under 1,000", 2: "1,000-4,999", 3: "5,000-9,999", 4: "10,000-19,999", 5: "20,000+"}
SECTORS_4YR = {1, 2}                # public and private nonprofit 4-year
# Carnegie size & setting codes that mean a 4-year campus where students mostly live on or near campus
RESIDENTIAL = {7, 8, 10, 11, 13, 14, 16, 17}
NOT_STUDENT_RENTALS = re.compile(r"naval academy|military academy|global campus|seminary|theological", re.I)

# Used only when the IPEDS download fails: (name, city, state, lat, lon, size code). Locations approximate.
BUILTIN = [
    ("University of Maryland-College Park", "College Park", "MD", 38.9869, -76.9426, 5),
    ("Towson University", "Towson", "MD", 39.3929, -76.6094, 4),
    ("University of Maryland-Baltimore County", "Baltimore", "MD", 39.2557, -76.7110, 4),
    ("Johns Hopkins University", "Baltimore", "MD", 39.3299, -76.6205, 5),
    ("Morgan State University", "Baltimore", "MD", 39.3433, -76.5849, 3),
    ("Loyola University Maryland", "Baltimore", "MD", 39.3473, -76.6207, 3),
    ("Salisbury University", "Salisbury", "MD", 38.3446, -75.6058, 3),
    ("Bowie State University", "Bowie", "MD", 39.0187, -76.7586, 3),
    ("Frostburg State University", "Frostburg", "MD", 39.6524, -78.9369, 2),
    ("University of Baltimore", "Baltimore", "MD", 39.3053, -76.6178, 2),
    ("Coppin State University", "Baltimore", "MD", 39.3088, -76.6596, 2),
    ("Stevenson University", "Owings Mills", "MD", 39.4440, -76.8130, 2),
    ("McDaniel College", "Westminster", "MD", 39.5771, -77.0006, 2),
    ("Hood College", "Frederick", "MD", 39.4210, -77.4206, 2),
    ("Mount St. Mary's University", "Emmitsburg", "MD", 39.6800, -77.3510, 2),
    ("Goucher College", "Towson", "MD", 39.4092, -76.5944, 2),
    ("Washington College", "Chestertown", "MD", 39.2183, -76.0686, 2),
    ("St. Mary's College of Maryland", "St. Mary's City", "MD", 38.1896, -76.4305, 2),
    ("University of Maryland Eastern Shore", "Princess Anne", "MD", 38.2093, -75.6824, 2),
    ("George Washington University", "Washington", "DC", 38.8997, -77.0486, 5),
    ("Georgetown University", "Washington", "DC", 38.9076, -77.0723, 5),
    ("Howard University", "Washington", "DC", 38.9227, -77.0194, 4),
    ("American University", "Washington", "DC", 38.9365, -77.0878, 4),
    ("Catholic University of America", "Washington", "DC", 38.9363, -76.9988, 3),
    ("University of the District of Columbia", "Washington", "DC", 38.9436, -77.0650, 2),
    ("Gallaudet University", "Washington", "DC", 38.9070, -76.9930, 2),
    ("University of Delaware", "Newark", "DE", 39.6780, -75.7506, 5),
    ("Delaware State University", "Dover", "DE", 39.1866, -75.5428, 3),
    ("Pennsylvania State University-Main Campus", "University Park", "PA", 40.7982, -77.8599, 5),
    ("Temple University", "Philadelphia", "PA", 39.9812, -75.1554, 5),
    ("University of Pennsylvania", "Philadelphia", "PA", 39.9522, -75.1932, 5),
    ("Drexel University", "Philadelphia", "PA", 39.9566, -75.1899, 5),
    ("Villanova University", "Villanova", "PA", 40.0347, -75.3378, 4),
    ("Saint Joseph's University", "Philadelphia", "PA", 39.9947, -75.2393, 3),
    ("La Salle University", "Philadelphia", "PA", 40.0385, -75.1545, 2),
    ("West Chester University of Pennsylvania", "West Chester", "PA", 39.9524, -75.5980, 4),
    ("Millersville University of Pennsylvania", "Millersville", "PA", 39.9971, -76.3546, 3),
    ("Shippensburg University of Pennsylvania", "Shippensburg", "PA", 40.0599, -77.5194, 3),
    ("Commonwealth University of Pennsylvania", "Bloomsburg", "PA", 41.0085, -76.4464, 4),
    ("Kutztown University of Pennsylvania", "Kutztown", "PA", 40.5114, -75.7843, 3),
    ("East Stroudsburg University of Pennsylvania", "East Stroudsburg", "PA", 40.9957, -75.1747, 3),
    ("Indiana University of Pennsylvania-Main Campus", "Indiana", "PA", 40.6146, -79.1612, 3),
    ("University of Pittsburgh-Pittsburgh Campus", "Pittsburgh", "PA", 40.4444, -79.9608, 5),
    ("Carnegie Mellon University", "Pittsburgh", "PA", 40.4433, -79.9436, 4),
    ("Duquesne University", "Pittsburgh", "PA", 40.4364, -79.9910, 3),
    ("Lehigh University", "Bethlehem", "PA", 40.6069, -75.3783, 3),
    ("University of Scranton", "Scranton", "PA", 41.4062, -75.6566, 3),
    ("Pennsylvania State University-Penn State Harrisburg", "Middletown", "PA", 40.2045, -76.7454, 2),
    ("York College of Pennsylvania", "York", "PA", 39.9476, -76.7300, 2),
    ("Dickinson College", "Carlisle", "PA", 40.2025, -77.1999, 2),
    ("Gettysburg College", "Gettysburg", "PA", 39.8364, -77.2369, 2),
    ("Franklin and Marshall College", "Lancaster", "PA", 40.0498, -76.3201, 2),
    ("Bucknell University", "Lewisburg", "PA", 40.9545, -76.8840, 2),
    ("Elizabethtown College", "Elizabethtown", "PA", 40.1489, -76.5944, 2),
    ("Messiah University", "Mechanicsburg", "PA", 40.1585, -76.9881, 2),
    ("Widener University", "Chester", "PA", 39.8607, -75.3563, 2),
    ("Susquehanna University", "Selinsgrove", "PA", 40.7987, -76.8737, 2),
    ("Wilkes University", "Wilkes-Barre", "PA", 41.2443, -75.8875, 2),
    ("Lafayette College", "Easton", "PA", 40.6985, -75.2091, 2),
    ("George Mason University", "Fairfax", "VA", 38.8316, -77.3121, 5),
    ("University of Virginia-Main Campus", "Charlottesville", "VA", 38.0336, -78.5080, 5),
    ("Virginia Commonwealth University", "Richmond", "VA", 37.5487, -77.4530, 5),
    ("James Madison University", "Harrisonburg", "VA", 38.4351, -78.8698, 5),
    ("Old Dominion University", "Norfolk", "VA", 36.8862, -76.3057, 5),
    ("William & Mary", "Williamsburg", "VA", 37.2707, -76.7075, 3),
    ("Norfolk State University", "Norfolk", "VA", 36.8485, -76.2614, 3),
    ("Liberty University", "Lynchburg", "VA", 37.3524, -79.1779, 5),
    ("University of Mary Washington", "Fredericksburg", "VA", 38.3010, -77.4747, 2),
    ("Christopher Newport University", "Newport News", "VA", 37.0646, -76.4945, 2),
    ("Longwood University", "Farmville", "VA", 37.2979, -78.3962, 2),
    ("University of Richmond", "Richmond", "VA", 37.5743, -77.5400, 2),
    ("Virginia State University", "Petersburg", "VA", 37.2370, -77.4197, 2),
    ("Shenandoah University", "Winchester", "VA", 39.1748, -78.1730, 2),
    ("Marymount University", "Arlington", "VA", 38.9047, -77.1225, 2),
    ("West Virginia University", "Morgantown", "WV", 39.6362, -79.9559, 5),
    ("Shepherd University", "Shepherdstown", "WV", 39.4340, -77.8040, 2),
    ("Fairmont State University", "Fairmont", "WV", 39.4840, -80.1640, 2),
]


def miles(lat1, lon1, lat2, lon2):
    r = 3958.8
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp, dl = math.radians(lat2 - lat1), math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def _int(v):
    try:
        return int(float(str(v).strip()))
    except (TypeError, ValueError):
        return None


def _float(v):
    try:
        return float(str(v).strip())
    except (TypeError, ValueError):
        return None


def parse_hd_zip(blob):
    """Rows of an IPEDS directory (HDyyyy.zip): every campus with a location."""
    with zipfile.ZipFile(io.BytesIO(blob)) as z:
        names = [n for n in z.namelist() if n.lower().endswith(".csv")]
        if not names:
            return []
        names.sort(key=lambda n: ("_rv" not in n.lower(), n))     # a revised file beats the first release
        raw = z.read(names[0])
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    rows = []
    reader = csv.DictReader(io.StringIO(text))
    setting_cols = None
    for r in reader:
        r = {(k or "").strip().upper(): (v or "").strip() for k, v in r.items()}
        if setting_cols is None:
            setting_cols = sorted((k for k in r if re.fullmatch(r"C\d\dSZSET", k)), reverse=True)
        lat, lon = _float(r.get("LATITUDE")), _float(r.get("LONGITUD"))
        if lat is None or lon is None or not r.get("INSTNM"):
            continue
        active = _int(r.get("CYACTIVE"))
        if active is not None and active not in (1, 3):
            continue
        rows.append({"id": f"ipeds{r.get('UNITID', '')}", "name": r["INSTNM"], "city": r.get("CITY", ""),
                     "state": r.get("STABBR", ""), "lat": lat, "lon": lon, "sector": _int(r.get("SECTOR")),
                     "size": _int(r.get("INSTSIZE")),
                     "setting": _int(r.get(setting_cols[0])) if setting_cols else None})
    return rows


def _fetch(url, timeout=60):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (compatible; listing_finder.py)"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def download(folder, fetch=None, today=None):
    """Newest IPEDS directory that downloads: (year, rows)."""
    fetch = fetch or _fetch
    year0 = (today or dt.date.today()).year
    errors = []
    for year in range(year0, year0 - 6, -1):
        url = IPEDS_URL.format(year=year)
        try:
            rows = parse_hd_zip(fetch(url))
        except (urllib.error.URLError, OSError, zipfile.BadZipFile, ValueError) as e:
            errors.append(f"{year}: {getattr(e, 'reason', e)}")
            continue
        if rows:
            return year, rows
    raise LookupError("couldn't download the IPEDS directory (" + "; ".join(errors[:3]) + ")")


def load(folder, refresh=False, fetch=None, today=None):
    """(rows, source text). Uses the saved copy for a year; downloads when it's missing, old, or refresh=True."""
    path = os.path.join(folder, CACHE_NAME)
    today = today or dt.date.today()
    saved = None
    try:
        with open(path, encoding="utf-8") as fh:
            saved = json.load(fh)
    except (OSError, ValueError):
        pass
    fresh = (saved and saved.get("rows")
             and (today - dt.date.fromisoformat(saved.get("downloaded", "2000-01-01"))).days <= CACHE_MAX_AGE)
    if fresh and not refresh:
        return saved["rows"], f"IPEDS {saved['year']} directory (U.S. Dept. of Education), saved {saved['downloaded']}"
    try:
        year, rows = download(folder, fetch, today)
        with open(path, "w", encoding="utf-8") as fh:
            json.dump({"year": year, "downloaded": today.isoformat(), "source": IPEDS_URL.format(year=year),
                       "rows": rows}, fh)
        return rows, f"IPEDS {year} directory (U.S. Dept. of Education), downloaded {today.isoformat()}"
    except LookupError as e:
        if saved and saved.get("rows"):
            return saved["rows"], f"IPEDS {saved['year']} directory, saved {saved['downloaded']} (refresh failed: {e})"
        rows = [{"id": "b_" + re.sub(r"[^a-z0-9]+", "_", n.lower()).strip("_")[:40], "name": n, "city": c,
                 "state": s, "lat": la, "lon": lo, "sector": None, "size": z, "setting": None}
                for n, c, s, la, lo, z in BUILTIN]
        return rows, f"built-in list of {len(rows)} large campuses, locations approximate ({e})"


def origin(text):
    """(label, lat, lon) for 'baltimore county', 'umd' or 'lat,lon'."""
    key = (text or "baltimore county").strip().lower()
    if key in ORIGINS:
        return ORIGINS[key]
    m = re.match(r"^\s*(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)\s*$", key)
    if m:
        return f"point {m.group(1)}, {m.group(2)}", float(m.group(1)), float(m.group(2))
    raise LookupError(f"unknown --from '{text}': use 'baltimore county', 'umd', or 'lat,lon'")


def select(rows, states=STATES_DEFAULT, within=200.0, min_students=5000, frm=None, only=None,
           residential=False):
    """Campuses worth a rental search, nearest first. Each gets 'miles' from the starting point."""
    label, olat, olon = frm or ORIGINS["baltimore county"]
    want = {s.strip().upper() for s in (states or "").split(",") if s.strip()}
    floor = max((c for c, lo in SIZE_FLOOR.items() if lo <= (min_students or 0)), default=1)
    picks = [p.strip().lower() for p in (only or "").split(",") if p.strip()]
    out = []
    for r in rows:
        if want and r["state"] not in want:
            continue
        if r.get("sector") is not None and r["sector"] not in SECTORS_4YR:
            continue
        if r.get("setting") == 18 or NOT_STUDENT_RENTALS.search(r["name"]):
            continue            # graduate-only schools, service academies, online campuses
        if residential and r.get("setting") is not None and r["setting"] not in RESIDENTIAL:
            continue
        if not picks and (r.get("size") or 0) < floor:
            continue
        if picks and not any(p in r["name"].lower() for p in picks):
            continue
        d = miles(olat, olon, r["lat"], r["lon"])
        if within and d > within:
            continue
        out.append({**r, "miles": round(d, 1), "key": r["id"]})
    out.sort(key=lambda r: r["miles"])
    return out


def clusters(campuses, cluster_miles=15.0, radius=3.0, max_radius=100.0):
    """Group nearby campuses so one search covers several: biggest campus first, then everything within
    cluster_miles of it. Each area's search radius reaches radius miles past its farthest campus."""
    left = sorted(campuses, key=lambda c: (-(c.get("size") or 0), c["miles"], c["name"]))
    areas = []
    while left:
        seed = left[0]
        members = [c for c in left if miles(seed["lat"], seed["lon"], c["lat"], c["lon"]) <= cluster_miles]
        far = max(miles(seed["lat"], seed["lon"], c["lat"], c["lon"]) for c in members)
        areas.append({"key": f"area{len(areas) + 1}", "name": seed["name"], "lat": seed["lat"], "lon": seed["lon"],
                      "radius": round(min(max_radius, far + radius + 0.5), 1),
                      "campuses": [c["key"] for c in members]})
        ids = {c["key"] for c in members}
        left = [c for c in left if c["key"] not in ids]
    return areas


def size_text(c):
    return SIZE_LABEL.get(c.get("size"), "size unknown") + " students"
