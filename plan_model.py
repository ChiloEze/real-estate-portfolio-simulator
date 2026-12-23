#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
plan_model.py - Chilo's rental-portfolio planner and listing fitter.

Standard library only (Python 3.8+). In Windows PowerShell use `py` or `python`:

  py plan_model.py plan                         # chosen plan, falling-rate path
  py plan_model.py plan --rates flat            # rates stay at today's level
  py plan_model.py plan --csv plan.csv --md plan.md
  py plan_model.py compare                      # every rate scenario side by side
  py plan_model.py ratio                        # rent ratio needed, year by year
  py plan_model.py solve                        # highest house price that still works
  py plan_model.py fit --price 325000 --beds 5 --rent 850
  py plan_model.py fit --price 355000 --beds 4 --distance 0.8 --hoa 343 --tax 5581 --type condo
  py plan_model.py fittext listings.txt         # plain-text listings (scraper output or pasted)
  py plan_model.py fitcsv listings.csv          # CSV listings
  py plan_model.py plan --set price0=340000 --set rent_per_room=875   # change any input on the fly
  py plan_model.py plan --houses houses.json    # use the real houses you saved with assign_house.py
  py plan_model.py plan --houses houses.json --actuals actual_costs.csv   # ...and the costs you really paid

Each run also loads, from this folder: rent_fit.json (local rents fitted by listing_finder.py rents) and this
week's 30-year mortgage rate from Freddie Mac's survey (cached in rates_cache.json; --no-live skips it). Property
tax uses the published FY2027 Prince George's County and town rates in TAX_TABLE below.

Every number is an input. Change DEFAULTS below, or put only the keys you want
to change in a JSON file and pass --config my.json, e.g.
  {"price0": 340000, "rent_per_room": 875, "rates": {"2027": 0.07, "2030": 0.06}}
"""
import argparse
import codecs
import copy
import csv
import io
import math
import datetime as dt
import json
import os
import re
import sys
import urllib.request

# ---------------------------------------------------------------------------
# Inputs
# ---------------------------------------------------------------------------
DEFAULTS = {
    # timeline
    "start_year": 2027,              # first purchase
    "end_year": 2060,
    "live_in_years": 4,              # buy and live in a new house each of the first N years
    "retire_year": 2050,
    "birth_year": 2005,              # 22 at the first purchase in 2027
    # the house you target
    "price0": 325000,                # purchase price in start_year
    "price_growth": 0.03,
    "beds": 5,
    "max_unrelated": 5,              # Prince George's County cap when the owner doesn't live there
    # rent
    "rent_per_room": 850,            # in start_year
    "rent_growth": 0.02,
    "vacancy": 0.03,
    # used when there is no local rent fit yet (rent_fit.json from listing_finder.py rents): [max miles, rent per room]
    "rent_by_distance": [[1.0, 900], [2.5, 850], [5.0, 775], [999, 700]],
    "typical_distance_mi": 1.5,      # where a plan-estimate house sits, for its fitted rent
    "rent_band_fallback": 0.08,      # +/- competitive band around the rent when there is no local fit
    # property tax for plan-estimate houses: None = price x the FY rate of plan_jurisdiction (TAX_TABLE below);
    # a number (share of price) overrides it
    "tax_rate": None,
    "plan_jurisdiction": "College Park",
    # Prince George's County rent stabilization (PRSA, CB-055-2024): yearly increase allowance for regulated units,
    # July 1, 2026 - June 30, 2027. Exempt: a natural person owning this many county rental units or fewer, and units
    # completed on or after January 1, 2000.
    "rent_cap_pct": 0.057,
    "rent_cap_exempt_units": 5,
    "rent_cap_built_before": 2000,
    "tax_growth": 0.03,
    # insurance: share of purchase price (Maryland average about $2,124 for $350k coverage);
    # landlord policies about 25% more. Set the *_fixed keys to use flat dollars instead.
    "ins_home_pct": 0.0061,
    "ins_landlord_mult": 1.25,
    "ins_home_fixed": None,
    "ins_landlord_fixed": None,
    "cost_growth": 0.03,
    # running costs per house per year (grow with cost_growth)
    "repairs": 2500,
    "capex_fund": 1500,              # roofs, furnaces, appliances
    "licenses": 800,                 # rental license, lead certificate, inspections
    "furnishing": 2000,              # once, at purchase
    "hoa_monthly": 0,
    # interest rates: a scenario name from RATE_PATHS, or {"year": rate} (missing years use the last given)
    "rates": "falling",
    "fha_spread": 0.0,               # FHA vs conventional owner-occupied rate
    "investment_spread": 0.0075,     # rental (investment) loans
    "dscr_spread": 0.0100,           # DSCR loans past the conventional limit
    # loans
    "fha_down": 0.035,
    "fha_upfront_mip": 0.0175,       # financed into the loan
    "fha_annual_mip": 0.0055,        # for the life of the loan unless refinanced
    "conv_home_down": 0.05,
    "conv_pmi": 0.005,
    "rental_down": 0.20,
    "dscr_down": 0.25,
    "closing_pct": 0.03,
    "inspection": 600,
    "cash_to_close_override": None,  # e.g. 45000 to force a flat cash-to-close per live-in house
    "loan_years": 30,
    # plan rules
    "buy_budget_from_job": 20000,    # most you put in for a rental after the live-in years
    "mortgage_cap": 9,               # payoff year once you hold this many mortgages
    "conventional_limit": 10,        # past this, new loans are DSCR
    # refinancing
    "refinance": True,
    "refi_cost_pct": 0.025,
    "refi_max_breakeven_months": 36,
    "refi_min_drop": 0.0075,         # rate must drop this much (unless the refi ends mortgage insurance)
    "invest_refi_max_ltv": 0.75,     # rental houses need 25% equity to refinance
    # retirement
    "spend0": 150000,                # first year after retire_year
    "spend_growth": 0.03,
    # management
    "mgmt_self_until": 2030,
    "mgmt_leasing_until": 2032,
    "mgmt_leasing_cost": 8000,
    "mgmt_full_until": 2049,
    "mgmt_full_pct": 0.09,
    "mgmt_salary": 100000,
    "mgmt_salary_year": 2047,        # salary is stated in this year's dollars
    # professionals
    "cpa_schedule": [[2030, 1500], [2039, 3500], [2049, 7500], [9999, 12500]],
    "attorney": {"2027": 2000, "2040": 10000},
    # umbrella insurance
    "umbrella_personal_base": 400,
    "umbrella_personal_per_house": 100,
    "umbrella_commercial_year": 2033,
    "umbrella_commercial_base": 2000,
    "umbrella_commercial_per_house": 150,
    # listing-fit thresholds (multiples of the break-even rent ratio), used when fit_curve is "multiplier"
    "fit_strong": 1.25,
    "fit_min": 1.15,
    # The fit curve. "ideal": a listing is judged by the method method_schedule names for its purchase year.
    # Break-even = first-year cash flow 0 at rental_down; target (STRONG FIT) = first-year cash flow / cash put
    # in equals that year's rental mortgage rate, i.e. as good as paying that much off a loan; FIT (minimum) is
    # halfway between. "multiplier": the old 1.15x / 1.25x of a 20%-down student rental's break-even.
    "fit_curve": "ideal",
    # [first year, last year, method]: house #1 stays rooms to students; everything bought later is judged as a
    # sober living home (the best combined plan, Dec 2026). Methods: student, family, sober.
    "method_schedule": [[2027, 2027, "student"], [2028, 2060, "sober"]],
    "flip_years": [2031, 2050],     # years the plan also flips houses on the side
    "cash_years": [2052, 2060],     # years the plan buys its sober homes in cash (no mortgage)
    # the combined plan (the dashboard's year-by-year table): each house is run the way method_schedule says for
    # the year you buy it once you move out; flips on the side in flip_years; buying stops after end_year and the
    # table runs on to hold_until. strategy "students" is the original plan: every house rents rooms to students.
    "strategy": "hybrid",
    "hold_until": 2070,
    "hybrid_mortgage_cap": 11,      # payoff year once you hold this many mortgages
    "flip_burst": 3,                # most rentals bought in a year when the flips send over a lot of money
    "flip_burst_min": 50000,        # ...more than this
    "flip_arv0": 400000,            # a typical flip's resale price in start_year (grows with price_growth)
    "flip_repairs_share": 0.20,     # rehab as a share of the resale price
    "flip_max_loan_arv": 0.75,      # hard-money lenders cap the loan near 75% of the resale price
    "flip_deals_per_year": {"school": 1.0, "work": 2.0, "retired": 2.0},   # deals you can win at 75% all-in
    "flip_deal_scale": 0.05,        # e times as many deals for every 5 points more you're willing to pay
    "flip_concurrent": {"school": 1, "work": 2, "retired": 2},          # flips at a time
    "flip_school_until": 2029,
    "flip_overhead": 3000,          # LLC, CPA share, business insurance, per year
    # sober living, 2027 dollars (Vanderburgh Sober Living's 2026 Maryland model + a hired operator)
    "sober_beds": 10,               # most beds a house gets: 2 per bedroom up to this
    "sober_bed_rent": 928,          # per shared bed per month
    "sober_vacancy": 0.18,
    "sober_mentor_beds": 1,         # free bed for the live-in house mentor
    "sober_fees_per_bed": 47.3,     # intake + laundry, per bed per month
    "sober_opex_per_bed": 75.8,     # utilities, drug screens, supplies, marketing, per bed per month
    "sober_gl_insurance": 4017,     # general liability per house per year
    "sober_operator": 11124,        # hired operator per house per year
    "sober_wear_per_bed": 150,      # extra repairs per bed per year
    "sober_licenses": 1300,
    "sober_furnish_per_bed": 1030,
    # whole house to a family
    "family_rent_share": 0.93,      # whole-house rent / rooms rent for the same house (PG 5-bed lower quartile)
    "family_mgmt_pct": 0.08,
    "family_repairs": 2000,
    # flips (plan_model.py flip): most to pay all-in as a share of resale, hard-money terms, costs
    "flip_target_ratio": 0.78,
    "flip_hm_rate": 0.11, "flip_hm_points": 0.02, "flip_loan_share": 0.85, "flip_hold_months": 6,
    "flip_buy_closing": 0.03, "flip_sell_costs": 0.08, "flip_holding_month": 800,
    # real houses by house number, e.g. {"1": {"address": ..., "price": 350000, "beds": 6,
    # "rent_per_room": 850, "tax": 6044, "hoa": 0}}. assign_house.py fills this from houses.json.
    # Every house number not listed here uses the plan's estimate (price0, beds, rent_per_room, tax_rate).
    "houses": {},
    # costs you really paid, from actual_costs.csv (actual_cost.py writes it); each replaces the plan's estimate
    "actuals": [],
    # filled in by prepare(): this week's mortgage rate, the local rent fit and its competitive band
    "live_rate": None,
    "rent_fit": None,
    "rent_band": None,
}

# 30-year fixed, owner-occupied. 2026-2029 anchored to Freddie Mac's weekly survey (7.21% on
# Dec 3, 2026), Fannie Mae's Nov 2026 forecast (7.2% in 2027-2028) and the MBA's Nov 2026 forecast
# (7.1% end of 2027, 7.0% end of 2028, 6.9% end of 2029). After 2029 the falling path is an
# assumption: about 0.2-0.25 point a year down to 6.0% by 2033, then flat.
RATE_PATHS = {
    "falling": {"2026": 0.0721, "2027": 0.072, "2028": 0.071, "2029": 0.069, "2030": 0.067,
                "2031": 0.065, "2032": 0.0625, "2033": 0.060},
    "flat": {"2026": 0.0721, "2027": 0.072},
    "old": {"2026": 0.065},          # the doc's earlier assumption (6.5% home / 7.25% rental)
    "rising": {"2026": 0.0721, "2027": 0.073, "2028": 0.075, "2030": 0.080},
}


# Prince George's County real property tax rates for fiscal 2027 (bills dated July 1, 2026), dollars per $100 of
# assessed value. County and town rates: Maryland SDAT, "Tax Rates 2026-2027 - Tax Table & Homestead Credit Caps"
# (July 2026). Special rates (M-NCPPC $0.294 + WSTC $0.026 + stormwater area 1 $0.054 = $0.374; Greenbelt $0.21,
# Bowie $0.32, Laurel $0.16): Prince George's County "Tax Facts 2027" and the Maryland DLS fiscal 2027 table.
# State rate $0.112. Rates change every July 1: update these numbers then (or ask Claude to).
TAX_TABLE = {
    "fiscal_year": 2027, "effective": "2026-07-01", "state": 0.112, "special": 0.374,
    # town: (county rate after the town's differential, town rate[, special rate if not 0.374])
    "towns": {
        "Unincorporated": (1.000, 0.0),
        "Berwyn Heights": (0.867, 0.55),
        "Bladensburg": (0.875, 0.74),
        "Bowie": (0.878, 0.58, 0.32),
        "Brentwood": (0.919, 0.357),
        "Cheverly": (0.902, 0.60),
        "College Park": (0.968, 0.335),
        "Colmar Manor": (0.903, 0.7079),
        "Cottage City": (0.929, 0.4538),
        "Edmonston": (0.908, 0.4239),
        "Greenbelt": (0.875, 0.8275, 0.21),
        "Hyattsville": (0.884, 0.63),
        "Landover Hills": (0.907, 0.52),
        "Laurel": (0.867, 0.71, 0.16),
        "Mount Rainier": (0.879, 0.75),
        "New Carrollton": (0.886, 0.5263),
        "North Brentwood": (0.98, 0.475),
        "Riverdale Park": (0.882, 0.689),
        "University Park": (0.881, 0.4763),
    },
    "sources": [
        "https://dat.maryland.gov/SiteAssets/Pages/Tax-Rates/Tax%20Rates%202026-2027%20-%20Tax%20Table%20&%20Homestead%20Credit%20Caps_July%202026_0926-A.pdf",
        "https://www.princegeorgescountymd.gov/sites/default/files/media-document/Tax%20Facts%202027.pdf",
    ],
}


def town_key(name):
    """'College Park city' / 'Berwyn Heights town' / 'college park' -> 'College Park'; unknown -> None."""
    if not name:
        return None
    base = re.sub(r"\s+(city|town|village|cdp)$", "", name.strip(), flags=re.I).lower()
    for k in TAX_TABLE["towns"]:
        if k.lower() == base:
            return k
    return None


def total_tax_rate(town=None):
    """Dollars per $100 of assessed value, state included. Unknown or blank town = unincorporated county."""
    row = TAX_TABLE["towns"].get(town_key(town) or "Unincorporated")
    special = row[2] if len(row) > 2 else TAX_TABLE["special"]
    return row[0] + row[1] + special + TAX_TABLE["state"]


# ---------------------------------------------------------------------------
# This week's mortgage rate (Freddie Mac's Primary Mortgage Market Survey, published every Thursday)
# ---------------------------------------------------------------------------
FRED_URL = "https://fred.stlouisfed.org/graph/fredgraph.csv?id=MORTGAGE30US"
PMMS_URL = "https://www.freddiemac.com/pmms/docs/PMMS_history.csv"


def _http_text(url, timeout=15):
    req = urllib.request.Request(url, headers={"User-Agent": "plan_model.py (personal rental planning)"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read().decode("utf-8", "replace")


def latest_30yr(text):
    """(YYYY-MM-DD, rate as a fraction) from the newest row of FRED's or Freddie Mac's CSV."""
    rows = [r for r in csv.reader(text.splitlines()) if r]
    head = [h.strip().lower() for h in rows[0]]
    col = head.index("mortgage30us") if "mortgage30us" in head else head.index("pmms30")
    for row in reversed(rows[1:]):
        try:
            v = float(row[col])
        except (ValueError, IndexError):
            continue
        d = row[0].strip()
        m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})$", d)
        if m:
            d = f"{m.group(3)}-{int(m.group(1)):02d}-{int(m.group(2)):02d}"
        return d, v / 100
    raise ValueError("no rate in the file")


def fetch_live_rate(folder, max_age_days=6, fetch=None):
    """Newest weekly 30-year rate; cached in rates_cache.json and refreshed when older than max_age_days."""
    fetch = fetch or _http_text
    path = os.path.join(folder, "rates_cache.json")
    try:
        with open(path, encoding="utf-8") as fh:
            cached = json.load(fh)
    except (OSError, ValueError):
        cached = None
    today = dt.date.today()
    if cached and (today - dt.date.fromisoformat(cached["fetched"])).days < max_age_days:
        return cached
    for name, url in (("FRED", FRED_URL), ("Freddie Mac", PMMS_URL)):
        try:
            d, v = latest_30yr(fetch(url))
        except Exception:  # network, format or anything else: try the next source, then the cache
            continue
        out = {"rate": v, "date": d, "source": f"Freddie Mac weekly survey ({name})", "fetched": today.isoformat()}
        try:
            with open(path, "w", encoding="utf-8") as fh:
                json.dump(out, fh, indent=1)
        except OSError:
            pass
        return out
    if cached:
        cached["stale"] = True
    return cached


# ---------------------------------------------------------------------------
# Local rent fit (rent_fit.json, written by listing_finder.py rents)
# ---------------------------------------------------------------------------
def load_rent_fit(folder):
    try:
        with open(os.path.join(folder, "rent_fit.json"), encoding="utf-8") as fh:
            fit = json.load(fh)
        return fit if all(k in fit for k in ("a", "b", "c", "lo", "hi", "year")) else None
    except (OSError, ValueError):
        return None


def fitted_rent(fit, miles, beds):
    """Per-room monthly rent in the fit's own year: a + b*distance + c*(beds-5), inside the data's range."""
    d = min(max(miles, fit.get("d_min", 0.0)), fit.get("d_max", 99.0))
    b = min(max(beds, fit.get("b_min", 3)), fit.get("b_max", 8))
    base = (fit.get("by_beds") or {}).get(str(int(round(b))))
    return (base if base is not None else fit["a"] + fit["c"] * (b - 5)) + fit["b"] * d


def fit_to_start(cfg, fit):
    return (1 + cfg["rent_growth"]) ** max(0, cfg["start_year"] - int(fit["year"]))


def prepare(cfg, folder, live=True, fetch=None):
    """Load this folder's rent fit and this week's mortgage rate into cfg. Returns lines saying what was used."""
    notes = []
    fit = load_rent_fit(folder)
    if fit:
        k = fit_to_start(cfg, fit)
        mid = fitted_rent(fit, cfg["typical_distance_mi"], cfg["beds"]) * k
        cfg["rent_fit"] = fit
        cfg["rent_per_room"] = round(mid)
        cfg["rent_band"] = (round(mid + fit["lo"] * k), round(mid + fit["hi"] * k))
        notes.append(f"Rent: ${cfg['rent_per_room']:,}/room for a {cfg['beds']}-bed house {cfg['typical_distance_mi']:g} mi "
                     f"from campus (market ${cfg['rent_band'][0]:,}-${cfg['rent_band'][1]:,}), fitted from "
                     f"{fit.get('n', '?')} RentCast rentals on {fit.get('as_of', '?')}")
    else:
        notes.append(f"Rent: no local fit yet, so ${cfg['rent_per_room']:,}/room "
                     f"(run: py listing_finder.py rents --campus umd)")
    if live and isinstance(cfg["rates"], str):
        lr = fetch_live_rate(folder, fetch=fetch)
        if lr:
            cfg["live_rate"] = {"year": int(lr["date"][:4]), "rate": lr["rate"], "date": lr["date"],
                                "source": lr["source"]}
            notes.append(f"Mortgage rate: {pct(lr['rate'])} 30-year average on {lr['date']} ({lr['source']})"
                         + ("; couldn't refresh it, so this is the last one saved" if lr.get("stale") else "")
                         + "; later years follow the forecast's steps from it")
        else:
            notes.append("Mortgage rate: couldn't reach Freddie Mac's weekly survey, so the built-in path is used")
    t = cfg["plan_jurisdiction"]
    notes.append(f"Property tax: FY{TAX_TABLE['fiscal_year']} published rates by town; plan-estimate houses use "
                 f"{t} ({total_tax_rate(t):.3f} per $100)")
    return notes


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def path_rate(cfg, year):
    path = cfg["rates"]
    if isinstance(path, str):
        path = RATE_PATHS[path]
    if isinstance(path, (int, float)):
        return float(path)
    years = sorted(int(y) for y in path)
    r = path[str(years[0])]
    for y in years:
        if y <= year:
            r = path[str(y)]
    return float(r)


def rate_at(cfg, year):
    """The scenario's rate; with this week's survey rate loaded, the path is moved to start from it."""
    r = path_rate(cfg, year)
    lr = cfg.get("live_rate")
    if lr and isinstance(cfg["rates"], str) and year >= lr["year"]:
        r += lr["rate"] - path_rate(cfg, lr["year"])
    return r


def market(cfg, year):
    base = rate_at(cfg, year)
    return {"home": base, "fha": base + cfg["fha_spread"],
            "inv": base + cfg["investment_spread"], "dscr": base + cfg["dscr_spread"]}


def pmt(loan, rate, months):
    if loan <= 0:
        return 0.0
    if months <= 0:
        return loan
    if rate == 0:
        return loan / months
    m = rate / 12.0
    return loan * m / (1 - (1 + m) ** (-months))


def money(v, unicode_minus=False):
    """$12k / $1.23M style; '$0' for anything under $500."""
    if abs(v) < 500:
        return "$0"
    sign = ("−" if unicode_minus else "-") if v < 0 else ""
    v = abs(v)
    if v >= 1e6:
        return f"{sign}${v / 1e6:.2f}M"
    return f"{sign}${v / 1e3:.0f}k"


def money1(v):
    return f"${v / 1e3:.1f}k"


def pct(v, digits=2):
    return f"{v * 100:.{digits}f}%"


def load_houses(path):
    """houses.json written by assign_house.py: {"1": {...}, "2": {...}}"""
    try:
        with open(path, encoding="utf-8") as fh:
            data = json.load(fh)
    except FileNotFoundError:
        return {}
    return {str(int(k)): v for k, v in data.items()}


def load_cfg(config_path=None, rates=None, overrides=None):
    cfg = copy.deepcopy(DEFAULTS)
    if config_path:
        with open(config_path, encoding="utf-8") as fh:
            cfg.update(json.load(fh))
    if rates:
        cfg["rates"] = rates
    if overrides:
        cfg.update(overrides)
    if cfg.get("tax_rate") is None:     # plan-estimate houses: the published rate of the plan's town
        cfg["tax_rate"] = total_tax_rate(cfg.get("plan_jurisdiction")) / 100
    return cfg


# ---------------------------------------------------------------------------
# Insurance / tax helpers per house
# ---------------------------------------------------------------------------
def insurance(cfg, h, i, is_home):
    age = i - h["start"]
    grow = (1 + cfg["cost_growth"])
    if is_home:
        if cfg["ins_home_fixed"] is not None:
            return cfg["ins_home_fixed"] * grow ** i
        return h["price"] * cfg["ins_home_pct"] * grow ** age
    if cfg["ins_landlord_fixed"] is not None:
        return cfg["ins_landlord_fixed"] * grow ** i
    return h["price"] * cfg["ins_home_pct"] * cfg["ins_landlord_mult"] * grow ** age


def prop_tax(cfg, h, i):
    first = h["tax0"] if h.get("tax0") is not None else h["price"] * cfg["tax_rate"]
    return first * (1 + cfg["tax_growth"]) ** (i - h["start"])


def breakeven_ratio(cfg, price, rate, year_index=0, tax=None, hoa=None, months=360):
    """Monthly rent / price at which a 20%-down rental exactly covers all costs."""
    g = (1 + cfg["cost_growth"]) ** year_index
    tax = price * cfg["tax_rate"] if tax is None else tax
    hoa = cfg["hoa_monthly"] * g if hoa is None else hoa
    ins = (cfg["ins_landlord_fixed"] * g if cfg["ins_landlord_fixed"] is not None
           else price * cfg["ins_home_pct"] * cfg["ins_landlord_mult"])
    annual = (12 * pmt(price * (1 - cfg["rental_down"]), rate, months) + tax + ins
              + (cfg["repairs"] + cfg["capex_fund"] + cfg["licenses"]) * g + 12 * hoa)
    return annual / (12 * price * (1 - cfg["vacancy"]) * (1 - cfg["mgmt_full_pct"]))


# ---------------------------------------------------------------------------
# Actual costs you recorded with actual_cost.py (saved in actual_costs.csv)
# ---------------------------------------------------------------------------
COST_ALIASES = {
    "tax": "tax", "taxes": "tax", "property tax": "tax", "property taxes": "tax",
    "insurance": "insurance", "homeowners": "insurance", "landlord": "insurance", "policy": "insurance",
    "umbrella": "umbrella",
    "hoa": "hoa", "hoa dues": "hoa",
    "repairs": "repairs", "repair": "repairs",
    "capex": "capex", "big repairs": "capex", "replacements": "capex",
    "licenses": "licenses", "license": "licenses", "lead certificate": "licenses", "inspections": "licenses",
    "furnishing": "furnishing", "furniture": "furnishing",
    "closing": "closing", "closing costs": "closing",
    "rate": "rate", "mortgage rate": "rate", "interest rate": "rate",
    "management": "management", "manager": "management", "property manager": "management",
    "cpa": "cpa", "accountant": "cpa",
    "attorney": "attorney", "lawyer": "attorney",
    "rent": "rent", "rent collected": "rent",
}
HOUSE_YEARLY = ("tax", "insurance", "hoa", "repairs", "capex", "licenses", "rent")  # per house or all houses, per year
CARRY_FORWARD = ("tax", "insurance", "hoa")     # a house's actual becomes its base for later years
AT_PURCHASE = ("closing", "furnishing", "rate")  # per house: used when the plan buys that house
PORTFOLIO = ("umbrella", "management", "cpa", "attorney")


def _amount(s):
    s = (s or "").replace("$", "").replace(",", "").replace("%", "").strip().lower()
    if not s:
        return None
    mult = 1000.0 if s.endswith("k") else 1.0
    try:
        return float(s.rstrip("k")) * mult
    except ValueError:
        return None


def load_actuals(path):
    """actual_costs.csv: year, cost, house, amount, note. Missing file = no actual costs yet."""
    try:
        text = read_text(path)
    except (FileNotFoundError, OSError):
        return []
    out = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip().lower(): (v or "").strip() for k, v in r.items()}
        cost = COST_ALIASES.get(r.get("cost", "").lower())
        amount = _amount(r.get("amount"))
        if not cost or amount is None:
            continue
        try:
            year = int(float(r["year"])) if r.get("year") else None
            house = int(float(r["house"].lstrip("#"))) if r.get("house") else None
        except ValueError:
            continue
        out.append({"year": year, "cost": cost, "house": house, "amount": amount, "note": r.get("note", "")})
    return out


def index_actuals(entries):
    A = {"purchase": {}, "house_year": {}, "total_year": {}, "carry": {}}
    for e in entries:
        k, n, y, v = e["cost"], e["house"], e["year"], e["amount"]
        if k in AT_PURCHASE and n is not None:
            A["purchase"][(k, n)] = v
        elif k == "rate":
            continue                                   # a rate needs a house
        elif y is None:
            continue
        elif k in PORTFOLIO or n is None:
            A["total_year"][(k, y)] = v
        else:
            A["house_year"][(k, n, y)] = v
            if k in CARRY_FORWARD:
                A["carry"].setdefault((k, n), []).append((y, v))
    for lst in A["carry"].values():
        lst.sort()
    return A


# ---------------------------------------------------------------------------
# One run of the plan for a fixed list of yearly actions
#   actions: "live", "rental", "cash", "save", "payoff"
# Each row's "est" says which of that year's amounts are projections (shown with ~ in the table).
# ---------------------------------------------------------------------------
def sober_beds(cfg, beds):
    return min(cfg["sober_beds"], 2 * int(beds))


METHOD_WORDS = {"student": "rooms to students", "family": "a family rental", "sober": "a sober home"}


def method_words(cfg, method, beds=None):
    if method == "sober":
        return f"a {sober_beds(cfg, beds or cfg['beds'])}-bed sober home"
    return METHOD_WORDS.get(method, method)


def simulate(cfg, actions, detail=False):
    c = cfg
    hy = c.get("strategy") == "hybrid"
    xfer = flip_side(c)[1] if hy else {}
    actual = {int(k): v for k, v in (c.get("houses") or {}).items()}
    A = index_actuals(c.get("actuals") or [])
    H = []
    reserve = 0.0
    cash_prev = 0.0
    prev_cash_est = False
    rows = []
    n_months = 12 * c["loan_years"]

    def rate_txt(r, known):
        if known:                               # your locked rate, to the eighth of a point (6.875%)
            t = f"{r * 100:.3f}"
            return (t[:-1] if t.endswith("0") else t) + "%"
        return "~" + pct(r)

    for i, act in enumerate(actions):
        Y = c["start_year"] + i
        if hy:
            cash_prev += xfer.get(Y, 0.0)              # flip money moved over to the rentals this year
        g_rent = (1 + c["rent_growth"]) ** i
        g_cost = (1 + c["cost_growth"]) ** i
        plan_price = c["price0"] * (1 + c["price_growth"]) ** i
        price = plan_price
        mk = market(c, Y)
        upfront = 0.0
        refi_fees = closing_all = down_all = furn_all = ufmip_y = 0.0
        est = {"closing": False, "furnishing": False, "ufmip": False, "purchase": False}
        bought, refis, new = [], [], []
        purchases = {}

        # 1) refinance existing loans (every existing house is a rental by now)
        if c["refinance"]:
            for h in H:
                if h["bal"] <= 0 or h["months_left"] <= 12:
                    continue
                value = h["price"] * (1 + c["price_growth"]) ** (i - h["start"])
                ltv = h["bal"] / value
                if ltv > c["invest_refi_max_ltv"]:
                    continue
                new_rate = mk["inv"]
                old_m = h["pay"] + (h["mi"] if h["mi_on"] else 0.0)
                new_pay = pmt(h["bal"], new_rate, h["months_left"])
                saving = old_m - new_pay
                ends_mi = h["mi_on"]
                if saving <= 0:
                    continue
                if (h["rate"] - new_rate) < c["refi_min_drop"] and not ends_mi:
                    continue
                cost = c["refi_cost_pct"] * h["bal"]
                if cost / saving > c["refi_max_breakeven_months"]:
                    continue
                upfront += cost
                refi_fees += cost
                refis.append(f"refinance #{h['n']} {rate_txt(h['rate'], h['rate_known'])} -> ~{pct(new_rate)}"
                             + (" (ends mortgage insurance)" if ends_mi else ""))
                h.update(rate=new_rate, pay=new_pay, mi_on=False, kind="inv", rate_known=False)

        # 2) purchase (act "rental*3" buys three rentals)
        kind_act, _, times = act.partition("*")
        n_buy = (int(times) if times else 1) if kind_act in ("live", "rental", "cash") else 0
        for _buy in range(n_buy):
            first = not H
            mortgages = sum(1 for h in H if h["bal"] > 0)
            n_new = len(H) + 1
            real = actual.get(n_new)                   # a house you saved with assign_house.py
            price = float(real["price"]) if real else plan_price
            ufmip = 0.0
            if kind_act == "live":
                fha = first
                down_pct = c["fha_down"] if fha else c["conv_home_down"]
                down = price * down_pct
                base = price - down
                loan = base * (1 + c["fha_upfront_mip"]) if fha else base
                ufmip = base * c["fha_upfront_mip"] if fha else 0.0
                rate = mk["fha"] if fha else mk["home"]
                mi = base * (c["fha_annual_mip"] if fha else c["conv_pmi"]) / 12
                cash = (c["cash_to_close_override"] if c["cash_to_close_override"] is not None
                        else down + price * c["closing_pct"] + c["inspection"])
                kind = "fha" if fha else "conv"
                desc = "FHA, 3.5% down, live-in" if fha else "conventional, 5% down, live-in"
            elif kind_act == "rental":
                dscr = mortgages >= c["conventional_limit"]
                down = price * (c["dscr_down"] if dscr else c["rental_down"])
                loan = price - down
                rate = mk["dscr"] if dscr else mk["inv"]
                mi = 0.0
                cash = down + price * c["closing_pct"] + c["inspection"]
                kind = "dscr" if dscr else "inv"
                desc = ("DSCR, 25% down, rental" if dscr
                        else f"conventional, {int(round(c['rental_down'] * 100))}% down, rental")
            else:
                loan, rate, mi, kind = 0.0, 0.0, 0.0, "cash"
                down = price
                cash = price * (1 + c["closing_pct"]) + c["inspection"]
                desc = "bought in cash, no loan"
            # your real numbers for this house, where you recorded them
            r_act = A["purchase"].get(("rate", n_new)) if real else None
            if r_act is not None and loan > 0:
                rate = r_act / 100 if r_act > 1 else r_act
            rate_known = loan <= 0 or r_act is not None
            closing = cash - down                      # closing costs + inspection
            cl_act = A["purchase"].get(("closing", n_new)) if real else None
            if cl_act is not None:
                closing = cl_act
                cash = down + closing
            furn = c["furnishing"] * g_cost
            meth = method_for_year(c, Y) if hy else "student"
            beds_new = int(real["beds"]) if real else c["beds"]
            if hy and kind_act != "live":           # bought as a rental: furnished the way it will be run
                furn = (c["furnishing"] if meth == "student" else 0.0) * g_cost
                if meth == "sober":
                    furn += sober_beds(c, beds_new) * c["sober_furnish_per_bed"] * g_cost
            fu_act = A["purchase"].get(("furnishing", n_new)) if real else None
            if fu_act is not None:
                furn = fu_act
            est["closing"] |= cl_act is None
            est["furnishing"] |= fu_act is None and furn > 0
            est["ufmip"] |= ufmip > 0 and not rate_known
            est["purchase"] |= not real
            label = desc if loan <= 0 else f"{desc}, {rate_txt(rate, rate_known)}"
            if hy:
                label += (f"; {method_words(c, meth, beds_new)} once you move out" if kind_act == "live"
                          else f"; {method_words(c, meth, beds_new)}")
            upfront += cash + furn
            down_all += down
            closing_all += closing
            furn_all += furn
            ufmip_y += ufmip
            h = {"n": n_new, "price": price, "start": i, "kind": kind, "live": kind_act == "live",
                 "bal": loan, "orig": loan, "rate": rate, "months_left": n_months if loan > 0 else 0,
                 "pay": pmt(loan, rate, n_months), "mi": mi, "mi_on": mi > 0,
                 "paid": (Y if loan <= 0 else None), "furn": furn, "rate_known": rate_known, "real": bool(real),
                 "beds": int(real["beds"]) if real else c["beds"],
                 "rent_room": float(real["rent_per_room"]) if real and real.get("rent_per_room") else c["rent_per_room"],
                 "tax0": float(real["tax"]) if real and real.get("tax") is not None else None,
                 "hoa": float(real.get("hoa") or 0.0) if real else None,
                 "address": (real.get("address") or "") if real else "", "hist": {},
                 "built": int(real["year_built"]) if real and real.get("year_built") else None,
                 # a house outside Prince George's County has its own town's tenant limit and no county rent cap
                 "max_unrelated": int(real["max_unrelated"]) if real and real.get("max_unrelated") else c["max_unrelated"],
                 "rent_cap": bool(real.get("rent_cap", True)) if real else True}
            if hy:
                h.update(method=meth, sober_ready=meth == "sober" and kind_act != "live",
                         out=None if kind_act == "live" else Y)
            if real and real.get("rent_low") and real.get("rent_high"):
                h["band"] = (float(real["rent_low"]), float(real["rent_high"]))
            else:
                lo, hi = c.get("rent_band") or market_band(c, c["rent_per_room"])
                h["band"] = (h["rent_room"] * lo / c["rent_per_room"], h["rent_room"] * hi / c["rent_per_room"])
            H.append(h)
            new.append(h)
            where = (f"{h['address']} ({money(price)}, {h['beds']} bed): " if real
                     else f"plan estimate (~{money(price)}, {h['beds']} bed): ")
            bought.append(f"#{h['n']} {where}{label}")
            if detail:
                purchases[n_new] = {"price": price, "closing": closing, "furnishing": furn, "rate": rate,
                                    "down": down, "loan": loan}
        for k in ("closing", "furnishing"):          # a total you recorded for all of this year's purchases
            v = A["total_year"].get((k, Y))
            if v is not None and new:
                if k == "closing":
                    upfront += v - closing_all
                    closing_all = v
                else:
                    upfront += v - furn_all
                    furn_all = v
                est[k] = False

        home = None
        if i < c["live_in_years"]:
            lives = [h for h in H if h["live"]]
            home = lives[-1] if lives else None
        converted = []
        if hy:
            for h in H:
                if h is home or h["out"] is not None:
                    continue
                h["out"] = Y                           # you moved out: it is run its own way from this year
                converted.append((h["n"], h["method"], h["beds"]))
                if h["method"] == "sober" and not h["sober_ready"]:
                    cost = sober_beds(c, h["beds"]) * c["sober_furnish_per_bed"] * g_cost   # beds, mattresses
                    upfront += cost
                    furn_all += cost
                    est["furnishing"] = True
                    h["sober_ready"] = True

        def hoa_month(h):  # a real house's HOA grows from its purchase year
            if h["hoa"] is None:
                return c["hoa_monthly"] * g_cost
            return h["hoa"] * (1 + c["cost_growth"]) ** (i - h["start"])

        def resolve(h, cat, model):
            """(amount, is_projection) for one house: your recorded number, else the plan's estimate."""
            if not h["real"]:
                return model, True
            v = A["house_year"].get((cat, h["n"], Y))
            if v is not None:
                return v, False
            if cat in CARRY_FORWARD:
                first_year = c["start_year"] + h["start"]
                prior = [(y0, a) for (y0, a) in A["carry"].get((cat, h["n"]), []) if first_year <= y0 < Y]
                if prior:
                    y0, a = prior[-1]
                    if cat == "hoa":
                        return a * (1 + c["cost_growth"]) ** (Y - y0), True
                    base = h["hist"].get((cat, y0))
                    if base:
                        return model * a / base, True
            return model, True

        yc = {}
        for h in H:
            m_tax, m_ins = prop_tax(c, h, i), insurance(c, h, i, h is home)
            h["hist"][("tax", Y)], h["hist"][("insurance", Y)] = m_tax, m_ins
            yc[h["n"]] = {"tax": resolve(h, "tax", m_tax), "insurance": resolve(h, "insurance", m_ins),
                          "hoa": resolve(h, "hoa", 12 * hoa_month(h))}

        def piti(h):
            debt = (h["pay"] + (h["mi"] if h["mi_on"] else 0.0)) if h["bal"] > 0 else 0.0
            y = yc[h["n"]]
            return debt + y["tax"][0] / 12 + y["insurance"][0] / 12 + y["hoa"][0] / 12

        # 3) reserves and cash needed
        mort = [h for h in H if h["bal"] > 0]
        n = len(mort)
        months_res = {1: 6, 2: 6, 3: 5, 4: 4}.get(n, 3.5 if n <= 6 else 3)
        target = months_res * sum(piti(h) for h in mort) if mort else 3 * sum(piti(h) for h in H)
        if new and new[0]["bal"] > 0:
            share = 0.02 if n <= 4 else (0.04 if n <= 6 else 0.06)
            others = [h for h in mort if h not in new and h is not home]
            target = max(target, share * sum(h["bal"] for h in others)
                         + sum((2 if h["live"] else 6) * piti(h) for h in new))
        before = reserve
        need = upfront + target - reserve
        front = max(0.0, need - cash_prev)
        surplus = max(0.0, cash_prev - need)
        saved = max(0.0, min(front, target - before))
        reserve = target
        paid_now = []
        if act == "payoff":
            for h in sorted(mort, key=lambda x: x["bal"]):
                d = min(surplus, h["bal"])
                h["bal"] -= d
                surplus -= d
                if h["bal"] <= 1 and h["paid"] is None:
                    h["bal"] = 0.0
                    h["paid"] = Y
                    paid_now.append(h["n"])
                if surplus <= 0:
                    break
        reserve += surplus

        # 4) operating year
        cat = {k: 0.0 for k in HOUSE_YEARLY}
        flags = {k: False for k in HOUSE_YEARLY}
        flags["mortgage"] = False
        debt_y = interest_y = mi_y = 0.0
        per_house = {}
        ops_y = full_fee = 0.0
        managed = n_sober = 0
        for h in H:
            is_home = h is home
            # living there you rent every other bedroom; once you move out the county caps unrelated tenants
            rooms = max(0, h["beds"] - 1) if is_home else min(h["beds"], h.get("max_unrelated", c["max_unrelated"]))
            m_rent = rooms * h["rent_room"] * 12 * g_rent * (1 - c["vacancy"])
            m_lic, m_rep, ops = c["licenses"], c["repairs"], 0.0
            how = h.get("method", "student") if hy and not is_home else "student"
            if how == "sober":                         # beds, a free bed for the house mentor, intake and laundry fees
                nb = sober_beds(c, h["beds"])
                m_rent = ((nb - c["sober_mentor_beds"]) * c["sober_bed_rent"] * (1 - c["sober_vacancy"])
                          + nb * c["sober_fees_per_bed"]) * 12 * g_rent
                m_lic = c["sober_licenses"]
                ops = (nb * (c["sober_opex_per_bed"] * 12 + c["sober_wear_per_bed"]) + c["sober_gl_insurance"]
                       + c["sober_operator"]) * g_cost   # operator, utilities, screens, liability insurance, wear
                n_sober += 1
            elif how == "family":
                m_rent *= c["family_rent_share"]
                m_rep = c["family_repairs"]
            vals = {"rent": resolve(h, "rent", m_rent),
                    "tax": yc[h["n"]]["tax"], "insurance": yc[h["n"]]["insurance"], "hoa": yc[h["n"]]["hoa"],
                    "licenses": resolve(h, "licenses", m_lic * g_cost),
                    "repairs": resolve(h, "repairs", m_rep * g_cost),
                    "capex": resolve(h, "capex", c["capex_fund"] * g_cost)}
            ops_y += ops
            if hy and not is_home and how in ("student", "family"):
                managed += 1
                full_fee += vals["rent"][0] * (c["family_mgmt_pct"] if how == "family" else c["mgmt_full_pct"])
            for k, (v, e) in vals.items():
                cat[k] += v
                flags[k] |= e and abs(v) > 0
            debt = 0.0
            if h["bal"] > 0:
                flags["mortgage"] |= not (h["real"] and h["rate_known"])
                mi_m = h["mi"] if h["mi_on"] else 0.0
                for _ in range(12):                    # payments stop the month the loan is paid off
                    if h["bal"] <= 0:
                        break
                    interest = h["bal"] * h["rate"] / 12
                    pay = min(h["pay"], h["bal"] + interest)
                    interest_y += interest
                    mi_y += mi_m
                    debt += pay + mi_m
                    h["bal"] = max(0.0, h["bal"] - (pay - interest))
                    h["months_left"] -= 1
                if h["bal"] <= 1 and h["paid"] is None:
                    h["bal"] = 0.0
                    h["paid"] = Y
                    paid_now.append(h["n"])
            debt_y += debt
            if detail:
                per_house[h["n"]] = {k: v for k, (v, _) in vals.items()}
                per_house[h["n"]]["mortgage"] = debt
                if hy:
                    per_house[h["n"]]["sober_ops"] = ops
            # conventional PMI drops with equity (FHA MIP only ends by refinancing)
            if h["mi_on"] and h["kind"] == "conv" and h["bal"] > 0:
                age = i - h["start"] + 1
                value = h["price"] * (1 + c["price_growth"]) ** age
                ltv = h["bal"] / value
                if (2 <= age < 5 and ltv <= 0.75) or (age >= 5 and ltv <= 0.80) or h["bal"] <= 0.78 * h["price"]:
                    h["mi_on"] = False
        for k in HOUSE_YEARLY:                        # a total you recorded for all houses that year
            v = A["total_year"].get((k, Y))
            if v is not None:
                cat[k], flags[k] = v, False
        rent = cat["rent"]
        nh = len(H)
        if Y < c["umbrella_commercial_year"]:
            umb = c["umbrella_personal_base"] + c["umbrella_personal_per_house"] * max(0, nh - 1) if nh else 0.0
        else:
            umb = (c["umbrella_commercial_base"] + c["umbrella_commercial_per_house"] * max(0, nh - 5)) * g_cost
        if hy:
            # only rooms and family rentals need a manager; each sober home has its own operator (in sober_ops)
            if not managed or Y <= c["mgmt_self_until"]:
                mg, mgl = 0.0, ("You, on site" if (home is not None or managed) else "Operators only")
            elif Y <= c["mgmt_leasing_until"]:
                lease = c["mgmt_leasing_cost"] * (1 + c["cost_growth"]) ** (Y - c["mgmt_self_until"] - 1)
                mg, mgl = (lease, "Leasing-only service") if lease <= full_fee else (full_fee, "Full-service company")
            elif Y <= c["mgmt_full_until"]:
                mg, mgl = full_fee, "Full-service company"
            else:
                salary = c["mgmt_salary"] * (1 + c["cost_growth"]) ** (Y - c["mgmt_salary_year"])
                mg, mgl = (full_fee, "Full-service company") if full_fee <= salary else (salary, "Salaried manager")
            if n_sober:
                mgl = (mgl + " + " if mgl != "Operators only" else "") + (
                    f"{n_sober} sober-home operator{'s' if n_sober > 1 else ''}")
        elif Y <= c["mgmt_self_until"]:
            mg, mgl = 0.0, "You, on site"
        elif Y <= c["mgmt_leasing_until"]:
            mg = c["mgmt_leasing_cost"] * (1 + c["cost_growth"]) ** (Y - c["mgmt_self_until"] - 1)
            mgl = "Leasing-only service"
        elif Y <= c["mgmt_full_until"]:
            mg, mgl = c["mgmt_full_pct"] * rent, "Full-service company"
        else:
            mg = c["mgmt_salary"] * (1 + c["cost_growth"]) ** (Y - c["mgmt_salary_year"])
            mgl = "Salaried manager"
        cpa = next(fee for until, fee in c["cpa_schedule"] if Y <= until)
        att = float(c["attorney"].get(str(Y), 0))
        port = {"umbrella": umb, "management": mg, "cpa": cpa, "attorney": att}
        for k in PORTFOLIO:
            v = A["total_year"].get((k, Y))
            flags[k] = v is None and port[k] > 0
            if v is not None:
                port[k] = v
        umb, mg, cpa, att = port["umbrella"], port["management"], port["cpa"], port["attorney"]
        cost = (debt_y + cat["tax"] + cat["insurance"] + umb + cat["licenses"] + cat["repairs"] + cat["capex"]
                + cat["hoa"] + mg + cpa + att)
        if hy:
            cost += ops_y
        spend = c["spend0"] * (1 + c["spend_growth"]) ** (Y - c["retire_year"] - 1) if Y > c["retire_year"] else 0.0
        cash_flow = rent - cost
        # every dollar spent that doesn't come back as equity (down payments and loan principal are left out)
        total_cost = (interest_y + mi_y + ufmip_y + cat["tax"] + cat["insurance"] + umb + cat["repairs"]
                      + cat["capex"] + cat["licenses"] + cat["hoa"] + mg + cpa + att
                      + closing_all + furn_all + refi_fees)
        if hy:
            total_cost += ops_y
        cash_prev = cash_flow - spend
        value_all = sum(h["price"] * (1 + c["price_growth"]) ** (i - h["start"] + 1) for h in H)
        debt_all = sum(h["bal"] for h in H)
        be = breakeven_ratio(c, plan_price, mk["inv"], i)
        est.update(flags)
        est["refi_fees"] = refi_fees > 0
        est["cash_flow"] = any(est[k] for k in ("rent", "mortgage", "tax", "insurance", "umbrella", "hoa", "repairs",
                                                  "capex", "licenses", "management", "cpa", "attorney"))
        est["total_cost"] = any(est[k] for k in ("mortgage", "ufmip", "tax", "insurance", "umbrella", "hoa",
                                                   "repairs", "capex", "licenses", "management", "cpa", "attorney",
                                                   "closing", "furnishing", "refi_fees"))
        est["front"] = (est["cash_flow"] or prev_cash_est or est["closing"] or est["furnishing"]
                        or est["refi_fees"] or est["purchase"])
        prev_cash_est = est["cash_flow"]
        rent_live = rent_rental = None
        if detail and H:
            # break-even rent per room for each house: its own costs plus an even share of the portfolio's
            full = mgl.startswith("Full-service company")
            shared = (umb + cpa + att + (0.0 if full else mg)) / len(H)

            def be_room(h, live):
                ph = per_house[h["n"]]
                fixed = (ph["mortgage"] + ph["tax"] + ph["insurance"] + ph["hoa"] + ph["licenses"] + ph["repairs"]
                         + ph["capex"] + shared)
                rooms = max(1, h["beds"] - 1) if live else max(1, min(h["beds"], h.get("max_unrelated", c["max_unrelated"])))
                fee = 0.0 if live or not full else c["mgmt_full_pct"]
                return fixed / (12 * rooms * (1 - c["vacancy"]) * (1 - fee))
            if home is not None:
                rent_live = rent_range(be_room(home, True), home["band"][0] * g_rent, home["band"][1] * g_rent)
            rented = [h for h in H if h is not home and (not hy or h.get("method", "student") == "student")]
            if rented:
                lo, hi = c.get("rent_band") or market_band(c, c["rent_per_room"])
                n_pg = sum(1 for h in H if h.get("rent_cap", True))     # the county's law counts its own units
                regulated = (n_pg > c["rent_cap_exempt_units"] and i > 0
                             and any(h.get("rent_cap", True) for h in rented))
                cap = (c["rent_per_room"] * (1 + c["rent_growth"]) ** (i - 1) * (1 + c["rent_cap_pct"])
                       if regulated else None)
                rent_rental = rent_range(max(be_room(h, False) for h in rented), lo * g_rent, hi * g_rent, cap)
                rent_rental["regulated"] = regulated
        row = {
            "year": Y, "action": kind_act, "houses": nh, "bought": bought, "refis": refis,
            "bought_n": [h["n"] for h in new], "bought_kinds": [h["kind"] for h in new],
            "paid": sorted(set(paid_now)), "debt_free": sum(1 for h in H if h["paid"]),
            "mortgages": sum(1 for h in H if h["bal"] > 0),
            "rate_home": mk["home"], "rate_rental": mk["inv"],
            "breakeven_ratio": be, "target_ratio": be * c["fit_strong"],
            "manager": mgl, "mgmt": mg, "cpa": cpa, "attorney": att, "insurance": cat["insurance"] + umb,
            "umbrella": umb, "tax": cat["tax"], "licenses": cat["licenses"], "furnishing": furn_all,
            "interest": interest_y, "mortgage_ins": mi_y + ufmip_y, "repairs": cat["repairs"], "capex": cat["capex"],
            "hoa": cat["hoa"], "closing": closing_all, "refi_fees": refi_fees, "down_payments": down_all,
            "principal": debt_y - interest_y - mi_y,
            "rent": rent, "cash_flow": cash_flow, "spend": spend, "total_cost": total_cost,
            # this year's cash flow counts in this year's net worth (it is in the bank at year end)
            "front": front, "front_saved": saved, "net_worth": value_all - debt_all + reserve + cash_prev,
            "debt": debt_all, "reserve": reserve, "est": est,
        }
        if hy:
            row.update(sober_homes=n_sober, sober_ops=ops_y, flip_to_rentals=xfer.get(Y, 0.0), converted=converted,
                       bought_methods=[h["method"] for h in new])
            est["sober_ops"] = ops_y > 0
        if detail:
            row["per_house"], row["purchases"] = per_house, purchases
            row["rent_live"], row["rent_rental"] = rent_live, rent_rental
        rows.append(row)
    return rows


# ---------------------------------------------------------------------------
# The plan's rules decide each year's action
# ---------------------------------------------------------------------------
def build_plan(cfg):
    hy = cfg.get("strategy") == "hybrid"
    acts = []
    last = max(cfg["end_year"], cfg.get("hold_until") or cfg["end_year"]) if hy else cfg["end_year"]
    years = last - cfg["start_year"] + 1
    xfer = flip_side(cfg)[1] if hy else {}
    fy = cfg.get("flip_years") or (0, -1)
    for i in range(years):
        Y = cfg["start_year"] + i
        if i < cfg["live_in_years"]:
            acts.append("live")
            continue
        prev = simulate(cfg, acts)
        mortgages = prev[-1]["mortgages"]
        if hy and Y > cfg["end_year"]:                # past the last purchase year: hold and pay loans down
            acts.append("payoff" if mortgages > 0 else "save")
            continue
        if Y <= cfg["retire_year"]:
            if mortgages >= (cfg["hybrid_mortgage_cap"] if hy else cfg["mortgage_cap"]):
                acts.append("payoff")
                continue
            if hy:
                # your yearly budget goes to the flips while you flip; big flip transfers can buy several houses
                budget = 0.0 if fy[0] <= Y <= fy[1] else cfg["buy_budget_from_job"]
                most = cfg["flip_burst"] if xfer.get(Y, 0.0) > cfg["flip_burst_min"] else 1
                k = 0
                while k < most and simulate(cfg, acts + [buy_act(k + 1)])[-1]["front"] <= budget:
                    k += 1
                acts.append(buy_act(k) if k else "save")
                continue
            trial = simulate(cfg, acts + ["rental"])
            acts.append("rental" if trial[-1]["front"] <= cfg["buy_budget_from_job"] else "save")
        else:
            if mortgages > 0:
                acts.append("payoff")
                continue
            trial = simulate(cfg, acts + ["cash"])
            acts.append("cash" if trial[-1]["front"] <= 500 else "save")
    return acts, simulate(cfg, acts, detail=True)


def add_profit(rows):
    prev = 0.0
    for r in rows:
        r["profit"] = r["net_worth"] - prev - r["front"] + r["spend"]
        r["equity"] = r["profit"] - r["cash_flow"]
        prev = r["net_worth"]
    return rows


def summarize(cfg, rows):
    live = cfg["live_in_years"]
    at_retire = next((r for r in rows if r["year"] == cfg["retire_year"]), rows[-1])
    return {
        "houses_at_retire": at_retire["houses"],
        "debt_free_at_retire": at_retire["debt_free"],
        "houses_end": rows[-1]["houses"],
        "debt_free_end": rows[-1]["debt_free"],
        "fronted": sum(r["front"] for r in rows),
        "fronted_after_live_in": sum(r["front"] for r in rows[live:] if r["year"] <= cfg["retire_year"]),
        "retirement_shortfall": sum(r["front"] for r in rows if r["year"] > cfg["retire_year"]),
        "cash_flow_retire": at_retire["cash_flow"],
        "cash_flow_end": rows[-1]["cash_flow"],
        "net_worth_end": rows[-1]["net_worth"],
        "profit": rows[-1]["net_worth"] - sum(r["front"] for r in rows) + sum(r["spend"] for r in rows),
        "refinances": sum(len(r["refis"]) for r in rows),
    }


def buy_act(k):
    return "rental" if k == 1 else f"rental*{k}"


def act_code(a):
    kind, _, k = a.partition("*")
    return ACT_CODE[kind] * (int(k) if k else 1)


# ---------------------------------------------------------------------------
# Flips on the side (the combined plan): month by month, a deal at a time
# ---------------------------------------------------------------------------
_FLIP_CACHE = {}
FLIP_KEYS = ("start_year", "live_in_years", "retire_year", "price_growth", "cost_growth", "buy_budget_from_job",
             "flip_years", "flip_target_ratio", "flip_loan_share", "flip_arv0", "flip_repairs_share",
             "flip_hold_months", "flip_hm_rate", "flip_hm_points", "flip_max_loan_arv", "flip_buy_closing",
             "flip_sell_costs", "flip_holding_month", "flip_deals_per_year", "flip_deal_scale", "flip_concurrent",
             "flip_school_until", "flip_overhead")


def flip_deal(cfg, arv, lev):
    """(profit, cash you put in) for one flip bought at the target all-in ratio, borrowing `lev` of the cost."""
    X, m = cfg["flip_target_ratio"], cfg["flip_hold_months"]
    repairs = cfg["flip_repairs_share"] * arv
    purchase = X * arv - repairs
    loan = min(lev * (purchase + repairs), cfg["flip_max_loan_arv"] * arv)
    closing = cfg["flip_buy_closing"] * purchase
    points = cfg["flip_hm_points"] * loan
    interest = cfg["flip_hm_rate"] * loan * m / 12
    holding = cfg["flip_holding_month"] * (arv / cfg["flip_arv0"]) * m
    profit = arv * (1 - cfg["flip_sell_costs"]) - (purchase + repairs + closing + points + interest + holding)
    return profit, purchase + repairs - loan + closing + points + interest + holding


def flip_side(cfg):
    """(rows by year, money moved to the rentals by year). Your yearly budget goes in from the first year after
    the live-in years; profit above the cash for the next two flips moves to the rentals the next year, and
    everything moves after the last year."""
    fy = cfg.get("flip_years")
    if not fy:
        return [], {}
    key = repr([cfg.get(k) for k in FLIP_KEYS])
    if key in _FLIP_CACHE:
        return _FLIP_CACHE[key]
    start, end = fy
    lev, hold = cfg["flip_loan_share"], cfg["flip_hold_months"]
    capital, active, done, credit = 0.0, [], 0, 0.0
    rows, xfer = [], {}
    for Y in range(start, end + 1):
        i = Y - cfg["start_year"]
        put = cfg["buy_budget_from_job"] if Y >= cfg["start_year"] + cfg["live_in_years"] else 0.0
        capital += put
        stage = ("school" if Y <= cfg["flip_school_until"] else "work" if Y <= cfg["retire_year"] else "retired")
        per_year = cfg["flip_deals_per_year"][stage] * math.exp((cfg["flip_target_ratio"] - 0.75)
                                                                 / cfg["flip_deal_scale"])
        slots = cfg["flip_concurrent"][stage]
        profit_y, sold = 0.0, 0
        for mth in range(12):
            t = 12 * i + mth
            still = []
            for a in active:
                if a[0] == t:
                    capital += a[1]
                    profit_y += a[2]
                    sold += 1
                else:
                    still.append(a)
            active = still
            if Y == end and mth >= 12 - hold:
                continue                                # no new flips that can't sell by the last year
            credit = min(credit + per_year / 12.0, 1.0 + per_year / 12.0)
            arv = cfg["flip_arv0"] * (1 + cfg["price_growth"]) ** (t / 12.0)
            while credit >= 1.0 and len(active) < slots:
                top = lev if done >= 2 else min(lev, 0.85)
                avail = capital / (slots - len(active))
                pick = None
                for k in range(19):                     # own cash first, the loan for the rest
                    le = min(top, 0.05 * k)
                    prof, cash = flip_deal(cfg, arv, le)
                    if cash <= avail or (le >= top and cash <= capital):
                        pick = (prof, cash)
                        break
                    if le >= top:
                        break
                if pick is None:
                    break
                prof, cash = pick
                capital -= cash
                active.append([t + hold, cash + prof, prof])
                done += 1
                credit -= 1.0
        over = cfg["flip_overhead"] * (1 + cfg["cost_growth"]) ** i
        profit_y -= over
        capital -= over
        arv_next = cfg["flip_arv0"] * (1 + cfg["price_growth"]) ** (i + 1)
        keep = 0.0 if Y == end else 2 * flip_deal(cfg, arv_next, 0.0)[1] * 0.35   # working cash for two flips
        if capital > keep:
            xfer[Y + 1] = xfer.get(Y + 1, 0.0) + capital - keep
            capital = keep
        rows.append({"year": Y, "flip_profit": profit_y, "flips": sold, "put_in": put,
                     "flip_worth": capital + sum(a[1] - a[2] for a in active)})
    _FLIP_CACHE[key] = (rows, xfer)
    return rows, xfer


def merge_flips(cfg, rows):
    """Add the flips to the combined plan's rows: their profit, the money you put in, what they hold, and a plain
    description of each year."""
    frows, xfer = flip_side(cfg)
    F = {r["year"]: r for r in frows}
    fy = cfg.get("flip_years") or (0, -1)
    prev_houses = 0
    for r in rows:
        Y = r["year"]
        f = F.get(Y)
        r["flip_profit"] = f["flip_profit"] if f else 0.0
        r["flips_sold"] = f["flips"] if f else 0
        r["front_flips"] = f["put_in"] if f else 0.0
        r["flip_cash"] = f["flip_worth"] if f else 0.0       # cash in the flip business and houses being flipped
        r["front"] += r["front_flips"]
        r["net_worth"] += r["flip_cash"] + xfer.get(Y + 1, 0.0)
        r["total_cash_flow"] = r["cash_flow"] + r["flip_profit"]
        r["plan"] = plan_text(cfg, r, prev_houses, fy)
        prev_houses = r["houses"]
    return rows


def plan_text(cfg, r, prev_houses, fy):
    """One year of the combined plan in words, like the dashboard's year-by-year table."""
    Y, act, parts = r["year"], r["action"], []
    new = r["bought_n"]
    if act == "live" and new:
        n = new[0]
        beds = cfg["beds"]
        for h in (cfg.get("houses") or {}).items():
            if int(h[0]) == n:
                beds = int(h[1]["beds"])
        parts.append(f"Buy house #1 with FHA, live there, rent {beds - 1} rooms to students" if n == 1
                     else f"Buy house #{n} with 5% down and move in")
    elif act in ("rental", "cash") and new:
        k, m = len(new), (r.get("bought_methods") or ["student"])[0]
        nb = sober_beds(cfg, cfg["beds"])
        what = {"sober": (f"a sober home ({nb} beds)", f"{k} sober homes ({nb} beds each)"),
                "family": ("a family rental", f"{k} family rentals"),
                "student": ("a house to rent by the room", f"{k} houses to rent by the room")}[m][k > 1]
        kinds = set(r["bought_kinds"])
        how = ("in cash" if act == "cash" else "with 25% down (DSCR)" if kinds == {"dscr"}
               else f"with {cfg['rental_down'] * 100:g}-25% down" if "dscr" in kinds
               else f"with {cfg['rental_down'] * 100:g}% down")
        parts.append(f"Buy {what} {how}")
    for n, m, beds in r.get("converted", []):
        if m == "sober":
            done = f"into a {sober_beds(cfg, beds)}-bed sober home"
            parts.append(f"turn house #{n} {done}" if parts else f"Move out of house #{n} and turn it {done}")
        elif m == "family":
            parts.append(f"rent house #{n} to a family" if parts else f"Move out of house #{n} and rent it to a family")
        else:
            parts.append(f"rent house #{n}'s rooms to students" if parts
                         else f"Move out of house #{n} and rent its rooms to students")
    if act == "payoff":
        parts.append("pay down loans" + (f" (at the {cfg['hybrid_mortgage_cap']}-mortgage limit)"
                                         if Y <= cfg["retire_year"] else "")
                     + (" with the flip money" if r.get("flip_to_rentals") else ""))
    elif act == "save" and not new:
        parts.append("hold all houses" if Y > cfg["end_year"] else "save up: no purchase fits the budget yet")
    if Y == fy[0]:
        parts.append(f"start putting your ${cfg['buy_budget_from_job']:,.0f} a year toward flips")
    if r["flips_sold"]:
        parts.append(f"sell {r['flips_sold']} flip{'s' if r['flips_sold'] > 1 else ''}")
    if Y == fy[1]:
        parts.append("last flips")
    if Y == cfg["retire_year"]:
        parts.append("retire")
    t = "; ".join(parts) or "Hold"
    return t[0].upper() + t[1:]


def run(cfg):
    acts, rows = build_plan(cfg)
    if cfg.get("strategy") == "hybrid":
        merge_flips(cfg, rows)
    add_profit(rows)
    return acts, rows, summarize(cfg, rows)


# ---------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------
ACT_CODE = {"live": "L", "rental": "B", "save": "s", "payoff": "P", "cash": "C"}


def print_plan(cfg, rows, s):
    print(f"{'Year':<5}{'Act':<7}{'Hs':>3}{'Free':>5}{'Home':>7}{'Rental':>7}{'BE':>6}"
          f"{'CashFlow':>10}{'Front':>8}{'NetWorth':>10}  Notes")
    for r in rows:
        notes = r["bought"] + r["refis"] + ([f"paid off #{', #'.join(map(str, r['paid']))}"] if r["paid"] else [])
        print(f"{r['year']:<5}{r['action']:<7}{r['houses']:>3}{r['debt_free']:>5}"
              f"{pct(r['rate_home']):>7}{pct(r['rate_rental']):>7}{pct(r['breakeven_ratio']):>6}"
              f"{money(r['cash_flow']):>10}{money(r['front']):>8}{money(r['net_worth']):>10}  {'; '.join(notes)}")
    print_summary(s)


def print_summary(s, label=""):
    print(f"{label}houses {s['houses_at_retire']} at retirement ({s['debt_free_at_retire']} debt-free), "
          f"{s['houses_end']} at end ({s['debt_free_end']} debt-free) | you front {money(s['fronted'])} "
          f"({money(s['fronted_after_live_in'])} after live-in years"
          + (f", plus {money(s['retirement_shortfall'])} retirement shortfall" if s["retirement_shortfall"] >= 500 else "")
          + f") | cash flow {money(s['cash_flow_retire'])} "
          f"at retirement, {money(s['cash_flow_end'])} at end | net worth {money(s['net_worth_end'])} | "
          f"profit {money(s['profit'])} | refinances {s['refinances']}")


def k1(v):
    """$1.5k style, but $0 for nothing."""
    return "$0" if abs(v) < 50 else money1(v)


def tilde(text, value, projected, zero=500):
    """~ in front of a projected amount; your own numbers are shown plain (and so is a cost of $0)."""
    return "~" + text if projected and (zero == 0 or abs(value) >= zero) else text


def insurance_text(cfg, r, prev_houses):
    y, n = r["year"], r["houses"]
    live = cfg["live_in_years"]
    first = cfg["start_year"]
    cost = tilde(k1(r["insurance"]), r["insurance"], r["est"]["insurance"] or r["est"]["umbrella"], 50)
    if y == first:
        return (f"Get your P&C license and place your own policy: #1 homeowners + room rental; "
                f"personal umbrella $1M ({cost}). Lease requires every tenant to carry renters insurance "
                f"(tenants pay about $180 a year each; $0 to you)")
    if y < first + live:
        return f"#{n} homeowners + room rental; #{n - 1} switched to landlord; umbrella adds #{n} ({cost})"
    if y == first + live:
        return f"#{prev_houses} switched to landlord; {n} landlord policies + umbrella ({cost})"
    if y == cfg["umbrella_commercial_year"]:
        return (f"All houses move to one portfolio landlord policy; commercial umbrella $2M in the LLC's name; "
                f"manager checks tenants' renters insurance at every move-in and renewal ({cost})")
    if r["bought"]:
        return f"Portfolio adds #{n} ({cost})"
    return cost


def attorney_text(cfg, r):
    fee = tilde(money(r["attorney"]), r["attorney"], r["est"]["attorney"])
    if r["year"] == cfg["start_year"] and r["attorney"]:
        return f"Landlord attorney: lease template, LLC, first contract ({fee})"
    if r["attorney"] and r["year"] == 2040:
        return f"Estate attorney: will, trusts, family LLC ({fee})"
    if r["attorney"]:
        return fee
    return "As needed"


def to_markdown(cfg, rows):
    """The doc's year-by-year table. ~ marks projected amounts; amounts you recorded show without it."""
    m = lambda v: money(v, unicode_minus=True)  # noqa: E731
    head = ("| Year | Houses | Bought (loan and rate) | Paid off this year | Total debt-free | "
            "Market rates (home / rental) | Rent ratio needed (break-even / target) | "
            "Rent per room while you live there (charge between) | Rent per room as a rental (charge between) | "
            "Manager (yearly cost) | "
            "CPA (yearly fee) | Attorney | Insurance (yearly cost) | Property tax | "
            "Licenses, lead certificates & furnishing | Total actual cost (every expense; not down payments or loan principal) | "
            "Cash flow after all costs | Equity gained | Profit | You front (spent, saved) | Net worth |")
    sep = "| " + " | ".join(["---"] * 21) + " |"

    def rr_cell(rr):
        if not rr:
            return "—"
        if rr["short"]:
            return f"~${rr['be']:,.0f} to break even; market tops out at ~${rr['max']:,.0f}"
        cap = f" ({cfg['rent_cap_pct'] * 100:g}% cap)" if rr.get("capped") else ""
        return f"~${rr['min']:,.0f}–${rr['max']:,.0f}{cap}"
    lines = [head, sep]
    prev_houses = 0
    for r in rows:
        y, e = r["year"], r["est"]
        b = "; ".join(r["bought"]) if r["bought"] else {"save": "— (save year)",
                                                         "payoff": "— (payoff year)"}.get(r["action"], "—")
        if y == cfg["start_year"] + cfg["live_in_years"]:
            b += "; you move to an apartment"
        if y == cfg["retire_year"]:
            b += f"; you retire at {y - cfg['birth_year']}"
        if r["spend"]:
            b += f"; you spend {tilde(m(r['spend']), r['spend'], True)}"
        if r["refis"]:
            b += "; " + "; ".join(r["refis"]).replace(" -> ", " → ")
        for n_, m_, beds_ in r.get("converted", []):
            b += f"; house #{n_} becomes {method_words(cfg, m_, beds_)}"
        if r.get("flips_sold") or r.get("flip_profit"):
            b += (f"; flips: {r['flips_sold']} sold, {tilde(m(r['flip_profit']), r['flip_profit'], True)} profit"
                  + (f", {m(r['flip_to_rentals'])} moved to the rentals" if r.get("flip_to_rentals") else ""))
        paid = ", ".join("#" + str(x) for x in r["paid"]) or "—"
        other = tilde(k1(r["licenses"]), r["licenses"], e["licenses"], 50) + (
            f" + {tilde(k1(r['furnishing']), r['furnishing'], e['furnishing'], 50)} furnishing"
            if r["furnishing"] else "")
        flips_in = r.get("front_flips", 0.0)
        spent = r["front"] - r["front_saved"] - flips_in
        front = ("$0" if r["front"] < 500 else
                 f"{tilde(m(r['front']), r['front'], e['front'])} ({tilde(m(spent), spent, e['front'])} spent, "
                 + (f"{m(flips_in)} to flips, " if flips_in else "")
                 + f"{tilde(m(r['front_saved']), r['front_saved'], e['front'])} saved)")
        lines.append(
            f"| {y} | {r['houses']} | {b} | {paid} | {r['debt_free']} | "
            f"~{pct(r['rate_home'])} / ~{pct(r['rate_rental'])} | "
            f"~{pct(r['breakeven_ratio'])} / ~{pct(r['target_ratio'])} | "
            f"{rr_cell(r.get('rent_live'))} | {rr_cell(r.get('rent_rental'))} | "
            f"{r['manager']} ({tilde(m(r['mgmt']), r['mgmt'], e['management'])}) | "
            f"{tilde(k1(r['cpa']), r['cpa'], e['cpa'], 50)} | {attorney_text(cfg, r)} | "
            f"{insurance_text(cfg, r, prev_houses)} | {tilde(k1(r['tax']), r['tax'], e['tax'], 50)} | {other} | "
            f"{tilde(m(r['total_cost']), r['total_cost'], e['total_cost'], 0)} | "
            f"{tilde(m(r['cash_flow']), r['cash_flow'], e['cash_flow'], 0)} | {tilde(m(r['equity']), r['equity'], True, 0)} | "
            f"{tilde(m(r['profit']), r['profit'], True, 0)} | {front} | {tilde(m(r['net_worth']), r['net_worth'], True, 0)} |")
        prev_houses = r["houses"]
    s = summarize(cfg, rows)
    tot = lambda k: sum(r[k] for r in rows)  # noqa: E731
    anyest = lambda *ks: any(r["est"][k] for r in rows for k in ks)  # noqa: E731
    kinds = {}
    names = {"fha": "FHA", "conv": "live-in conventional", "inv": "rental conventional",
             "dscr": "DSCR", "cash": "bought in cash"}
    for r in rows:
        for kd in r["bought_kinds"]:
            kinds[names[kd]] = kinds.get(names[kd], 0) + 1
    order = ["FHA", "live-in conventional", "rental conventional", "DSCR", "bought in cash"]
    mix = ", ".join(f"{kinds[k]} {k}" for k in order if k in kinds)
    saved_total = tot("front_saved")
    flips_total = sum(r.get("front_flips", 0.0) for r in rows)
    t = lambda k, *flags: tilde(m(tot(k)), tot(k), anyest(*flags))  # noqa: E731
    lines.append(
        f"| Total | {s['houses_end']} | {mix} | | {s['debt_free_end']} | | | | | {t('mgmt', 'management')} | "
        f"{t('cpa', 'cpa')} | {t('attorney', 'attorney')}, plus cases as needed | {t('insurance', 'insurance', 'umbrella')} | "
        f"{t('tax', 'tax')} | {t('licenses', 'licenses')} + {t('furnishing', 'furnishing')} furnishing | "
        f"{t('total_cost', 'total_cost')} | {t('cash_flow', 'cash_flow')} | | {tilde(m(s['profit']), s['profit'], True)} | "
        f"{tilde(m(s['fronted']), s['fronted'], anyest('front'))} "
        f"({tilde(m(s['fronted'] - saved_total - flips_total), s['fronted'] - saved_total - flips_total, anyest('front'))} spent, "
        + (f"{m(flips_total)} to flips, " if flips_total else "")
        + f"{tilde(m(saved_total), saved_total, anyest('front'))} saved) | |")
    return "\n".join(lines)


FRONT_COLUMNS = ["you_front", "you_front_spent", "you_front_saved", "you_front_total"]
RATIO_COLUMNS = ("rate_home", "rate_rental", "breakeven_ratio", "target_ratio")


def write_csv(rows, path):
    """The plan table as a spreadsheet: whole dollars, plus a You front section after cash flow
    (what you put in from your job that year, the part spent, the part saved in the reserve, and the total so far)."""
    skip = ("bought", "refis", "paid", "bought_n", "bought_kinds", "est", "per_house", "purchases",
            "rent_live", "rent_rental", "front", "front_saved", "front_flips", "converted", "bought_methods")
    ranges = ["live_rent_min", "live_rent_max", "live_break_even", "rental_rent_min", "rental_rent_max",
              "rental_break_even", "rental_capped"]
    keys = [k for k in rows[0] if k not in skip] + ranges + ["bought", "refis", "paid", "projected"]
    flips = "flip_profit" in rows[0]

    def move(k, after):
        if k in keys and after in keys:
            keys.remove(k)
            keys.insert(keys.index(after) + 1, k)
    for k, after in (("plan", "action"), ("sober_homes", "houses"), ("sober_ops", "capex"), ("flip_cash", "reserve"),
                     ("flip_to_rentals", "flip_cash"), ("total_cash_flow", "cash_flow"), ("flips_sold", "cash_flow"),
                     ("flip_profit", "cash_flow")):
        move(k, after)
    anchor = "total_cash_flow" if "total_cash_flow" in keys else "cash_flow"
    at = keys.index(anchor) + 1 if anchor in keys else len(keys)
    keys[at:at] = FRONT_COLUMNS[:2] + (["you_front_flips"] if flips else []) + FRONT_COLUMNS[2:]

    def tidy(k, v):
        if isinstance(v, bool) or not isinstance(v, float):
            return v
        return round(v, 5) if k in RATIO_COLUMNS else int(round(v))
    total = 0.0
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:     # BOM so Excel reads it cleanly
        w = csv.DictWriter(fh, fieldnames=keys, extrasaction="ignore")
        w.writeheader()
        for r in rows:
            total += r["front"]
            lv, rt = r.get("rent_live") or {}, r.get("rent_rental") or {}
            flat = {"live_rent_min": lv.get("min", ""), "live_rent_max": lv.get("max", ""),
                    "live_break_even": lv.get("be", ""), "rental_rent_min": rt.get("min", ""),
                    "rental_rent_max": rt.get("max", ""), "rental_break_even": rt.get("be", ""),
                    "rental_capped": rt.get("capped", ""),
                    "you_front": r["front"], "you_front_flips": r.get("front_flips", 0.0),
                    "you_front_spent": r["front"] - r["front_saved"] - r.get("front_flips", 0.0),
                    "you_front_saved": r["front_saved"], "you_front_total": total}
            row = {**r, **flat, "bought": "; ".join(r["bought"]), "refis": "; ".join(r["refis"]),
                   "paid": " ".join(map(str, r["paid"])),
                   "projected": " ".join(("you_front" if k == "front" else k) for k, v in r["est"].items() if v)}
            w.writerow({k: tidy(k, row.get(k, "")) for k in keys})


# ---------------------------------------------------------------------------
# Solver: highest value of one input that still meets a goal
# ---------------------------------------------------------------------------
GOALS = {
    "houses_at_retire": lambda s, g: s["houses_at_retire"] >= g,
    "fronted_after_live_in": lambda s, g: s["fronted_after_live_in"] <= g,
    "net_worth_end": lambda s, g: s["net_worth_end"] >= g,
    "cash_flow_end": lambda s, g: s["cash_flow_end"] >= g,
}


def solve(cfg, key="price0", goal="houses_at_retire", target=12, lo=150000.0, hi=700000.0, iters=22, mode="max"):
    """mode="max": highest value that still meets the goal (e.g. house price).
    mode="min": lowest value that meets the goal (e.g. rent per room)."""
    ok = lambda v: GOALS[goal](run({**cfg, key: v})[2], target)  # noqa: E731
    good, bad = (lo, hi) if mode == "max" else (hi, lo)
    if not ok(good):
        return None
    if ok(bad):
        return bad
    for _ in range(iters):
        mid = (good + bad) / 2
        if ok(mid):
            good = mid
        else:
            bad = mid
    return good


# ---------------------------------------------------------------------------
# Listing fitter
# ---------------------------------------------------------------------------
def rent_for_distance(cfg, miles, beds=None):
    """Per-room rent in start-year dollars: the local fit when there is one, else the distance bands."""
    fit = cfg.get("rent_fit")
    if fit:
        return round(fitted_rent(fit, miles, beds or cfg["beds"]) * fit_to_start(cfg, fit))
    for max_mi, rent in cfg["rent_by_distance"]:
        if miles <= max_mi:
            return rent
    return cfg["rent_by_distance"][-1][1]


def market_band(cfg, rent, miles=None, beds=None):
    """(low, high) competitive per-room rent around a rent: the fit's spread when there is one, else +/- a share."""
    fit = cfg.get("rent_fit")
    if fit:
        k = fit_to_start(cfg, fit)
        return rent + fit["lo"] * k, rent + fit["hi"] * k
    f = cfg["rent_band_fallback"]
    return rent * (1 - f), rent * (1 + f)


def rent_range(be, low, high, cap=None):
    """What to charge per room: from the higher of break-even and the market's low end, up to the market's high end
    (or the rent stabilization cap). 'short' when even the top of the market doesn't cover costs."""
    top = high if cap is None else min(high, cap)
    return {"be": be, "low": low, "high": high, "min": max(be, low), "max": top,
            "capped": cap is not None and cap < high, "short": be > top}


def method_for_year(cfg, year):
    """The method the schedule names for a purchase in this year (student if none)."""
    sched = cfg.get("method_schedule") or []
    for first, last, m in sched:
        if first <= year <= last:
            return m
    if sched and year > max(last for _, last, _ in sched):
        return max(sched, key=lambda x: x[1])[2]      # past the schedule, its last method holds
    return "student"


def ideal_terms(cfg, price, year, method, beds, rent_per_room, tax=None, hoa=0.0, grow=True):
    """For a house bought in `year` and run by `method`: (gross monthly rent, monthly costs before rent,
    net dollars per $1 of gross rent, cash put in, rate, what one unit of rent is).
    grow=False keeps rents and costs in today's dollars (a real listing's price is today's) and uses only that
    year's mortgage rate; grow=True prices a typical house of that year."""
    i = (year - cfg["start_year"]) if grow else 0
    g = (1 + cfg["cost_growth"]) ** i
    gr = (1 + cfg["rent_growth"]) ** i
    rate = market(cfg, year)["inv"]
    tax = price * cfg["tax_rate"] if tax is None else tax
    ins = (cfg["ins_landlord_fixed"] * g if cfg["ins_landlord_fixed"] is not None
           else price * cfg["ins_home_pct"] * cfg["ins_landlord_mult"])
    down = cfg["rental_down"]
    debt = pmt(price * (1 - down), rate, 360) if down < 0.999 else 0.0
    cash_in = price * (down + cfg["closing_pct"]) + cfg["inspection"]
    rooms = min(beds, cfg["max_unrelated"])
    if method == "sober":
        n = min(cfg["sober_beds"], 2 * beds)
        gross = n * cfg["sober_bed_rent"] * gr
        fixed = (debt + tax / 12 + ins / 12 + hoa
                 + (cfg["repairs"] + cfg["capex_fund"] + cfg["sober_licenses"]) * g / 12
                 + (n * cfg["sober_opex_per_bed"] * 12 + cfg["sober_gl_insurance"] + cfg["sober_operator"]) * g / 12
                 + n * cfg["sober_wear_per_bed"] * g / 12
                 - n * cfg["sober_fees_per_bed"] * gr)
        per = (n - cfg["sober_mentor_beds"]) / n * (1 - cfg["sober_vacancy"]) if n else 0.0
        cash_in += n * cfg["sober_furnish_per_bed"] * g
        unit = ("bed", n)
    elif method == "family":
        gross = rooms * rent_per_room * cfg["family_rent_share"]
        fixed = (debt + tax / 12 + ins / 12 + hoa
                 + (cfg["family_repairs"] + cfg["capex_fund"] + cfg["licenses"]) * g / 12)
        per = (1 - cfg["vacancy"]) * (1 - cfg["family_mgmt_pct"])
        unit = ("house", 1)
    else:
        gross = rooms * rent_per_room
        fixed = (debt + tax / 12 + ins / 12 + hoa
                 + (cfg["repairs"] + cfg["capex_fund"] + cfg["licenses"]) * g / 12)
        per = (1 - cfg["vacancy"]) * (1 - cfg["mgmt_full_pct"])
        cash_in += cfg["furnishing"] * g
        unit = ("room", rooms)
    return gross, fixed, per, cash_in, rate, unit


def ideal_ratios(cfg, price, year, method, beds, rent_per_room, tax=None, hoa=0.0, grow=True):
    """(break-even, minimum, target) monthly rent / price for this house under the ideal fit curve."""
    gross, fixed, per, cash_in, rate, _ = ideal_terms(cfg, price, year, method, beds, rent_per_room, tax, hoa, grow)
    if per <= 0:
        return float("inf"), float("inf"), float("inf")
    be = fixed / per / price
    tgt = (fixed + rate * cash_in / 12) / per / price
    return be, (be + tgt) / 2, tgt


def flip_offer(cfg, arv, repairs, year=None, price=None):
    """Most to offer on a flip at the target all-in ratio and at break-even, and the profit at `price`."""
    def profit(p):
        loan = cfg["flip_loan_share"] * (p + repairs)
        m = cfg["flip_hold_months"]
        cost = (p + repairs + cfg["flip_buy_closing"] * p + cfg["flip_hm_points"] * loan
                + cfg["flip_hm_rate"] * loan * m / 12 + cfg["flip_holding_month"] * (arv / 400000) * m)
        return arv * (1 - cfg["flip_sell_costs"]) - cost
    lo, hi = 0.0, arv
    for _ in range(60):
        mid = (lo + hi) / 2
        lo, hi = (mid, hi) if profit(mid) > 0 else (lo, mid)
    return {"arv": arv, "repairs": repairs, "offer_target": max(0.0, cfg["flip_target_ratio"] * arv - repairs),
            "loan_share": cfg["flip_loan_share"],
            "offer_breakeven": lo, "profit_at_target": profit(max(0.0, cfg["flip_target_ratio"] * arv - repairs)),
            "price": price, "profit_at_price": profit(price) if price else None}


def fit_listing(cfg, price, beds, rent_per_room=None, tax=None, hoa=0.0, year=None,
                distance=None, ptype=None, year_built=None, address="", town=None, rent_low=None, rent_high=None):
    year = year or cfg["start_year"]
    mk = market(cfg, year)
    rent_source = "given"
    if rent_per_room is None:
        if distance is not None:
            rent_per_room = rent_for_distance(cfg, distance, beds)
            rent_source = f"{'local fit' if cfg.get('rent_fit') else 'estimated'} for {distance:.2f} mi"
        else:
            rent_per_room, rent_source = cfg["rent_per_room"], "plan default"
    if rent_low is None or rent_high is None:
        rent_low, rent_high = market_band(cfg, rent_per_room, distance, beds)
    tax_source = "listing"
    if tax is None:
        if town is not None:
            tax, tax_source = price * total_tax_rate(town) / 100, f"estimated: price x FY{TAX_TABLE['fiscal_year']} rate"
        else:
            tax, tax_source = price * cfg["tax_rate"], "estimated"
    rooms_rent = min(beds, cfg["max_unrelated"])
    rooms_home = max(0, beds - 1)
    upkeep = (cfg["repairs"] + cfg["capex_fund"] + cfg["licenses"]) / 12
    ins_l = (cfg["ins_landlord_fixed"] if cfg["ins_landlord_fixed"] is not None
             else price * cfg["ins_home_pct"] * cfg["ins_landlord_mult"]) / 12
    ins_h = (cfg["ins_home_fixed"] if cfg["ins_home_fixed"] is not None
             else price * cfg["ins_home_pct"]) / 12
    gross = rooms_rent * rent_per_room
    ratio = gross / price
    # as a rental: 20% down at the rental rate, full-service manager
    rental_cf = (gross * (1 - cfg["vacancy"]) * (1 - cfg["mgmt_full_pct"])
                 - pmt(price * (1 - cfg["rental_down"]), mk["inv"], 360) - tax / 12 - ins_l - upkeep - hoa)
    # living there: FHA 3.5% down, you + (beds - 1) tenants, no manager
    base = price * (1 - cfg["fha_down"])
    live_cf = (rooms_home * rent_per_room * (1 - cfg["vacancy"])
               - pmt(base * (1 + cfg["fha_upfront_mip"]), mk["fha"], 360)
               - base * cfg["fha_annual_mip"] / 12 - tax / 12 - ins_h - upkeep - hoa)
    ideal = cfg.get("fit_curve", "ideal") == "ideal"
    method = method_for_year(cfg, year) if ideal else "student"
    cy = cfg.get("cash_years") or (0, -1)
    cash = bool(ideal and cy[0] <= year <= cy[1])
    icfg = dict(cfg, rental_down=1.0) if cash else cfg     # the plan pays cash in these years
    if ideal:
        be, minimum, strong = ideal_ratios(icfg, price, year, method, beds, rent_per_room, tax, hoa, grow=False)
        g_, fx_, per_, _, _, unit = ideal_terms(icfg, price, year, method, beds, rent_per_room, tax, hoa, grow=False)
        gross, ratio = g_, g_ / price
        rental_cf = g_ * per_ - fx_
    else:
        be = breakeven_ratio(cfg, price, mk["inv"], 0, tax=tax, hoa=hoa)
        strong, minimum = be * cfg["fit_strong"], be * cfg["fit_min"]
        unit = ("room", rooms_rent)
    # break-even rent per room, living there (FHA, you in one room, no manager) and as a rental (20% down, manager)
    live_costs = (pmt(base * (1 + cfg["fha_upfront_mip"]), mk["fha"], 360) + base * cfg["fha_annual_mip"] / 12
                  + tax / 12 + ins_h + upkeep + hoa)
    rent_costs = pmt(price * (1 - cfg["rental_down"]), mk["inv"], 360) + tax / 12 + ins_l + upkeep + hoa
    live_be = live_costs / max(1, rooms_home) / (1 - cfg["vacancy"])
    rent_be = rent_costs / max(1, rooms_rent) / ((1 - cfg["vacancy"]) * (1 - cfg["mgmt_full_pct"]))
    if ratio >= strong:
        verdict = "STRONG FIT"
    elif ratio >= minimum:
        verdict = "FIT (minimum)"
    elif ratio >= be:
        verdict = "BREAK-EVEN ONLY"
    else:
        verdict = "NO FIT"
    rent_strong = strong * price / unit[1] if unit[1] else float("nan")

    def ok_at(p, need):
        # the tax bill follows the county's assessment, not what you pay, so it stays fixed as the price drops
        if ideal:
            b, mn, tg = ideal_ratios(icfg, p, year, method, beds, rent_per_room, tax, hoa, grow=False)
            return gross / p >= {cfg["fit_strong"]: tg, cfg["fit_min"]: mn, 1.0: b}[need]
        return gross / p >= breakeven_ratio(cfg, p, mk["inv"], 0, tax=tax, hoa=hoa) * need

    def ceiling(need):
        """Highest price at which the rent still meets this multiple of break-even (0 if no price does)."""
        lo, hi = 10000.0, max(price, 10000.0) * 6
        if not ok_at(lo, need):
            return 0.0
        for _ in range(50):
            mid = (lo + hi) / 2
            lo, hi = (mid, hi) if ok_at(mid, need) else (lo, mid)
        return lo
    max_price = ceiling(cfg["fit_strong"])
    max_fit, max_be = ceiling(cfg["fit_min"]), ceiling(1.0)
    flags = []
    if ideal and method == "sober" and unit[1] > cfg["max_unrelated"]:
        flags.append(f"sober home with {unit[1]} beds: above the {cfg['max_unrelated']}-unrelated-tenant limit, so it needs "
                     "the county's zoning approval or a fair-housing reasonable accommodation; confirm before you offer")
    if beds > cfg["max_unrelated"] and method == "student":
        flags.append(f"{beds} beds but only {cfg['max_unrelated']} unrelated tenants allowed once you move out")
    if beds < cfg["beds"] and method != "family":
        flags.append(f"only {beds} bedrooms; the plan assumes {cfg['beds']}")
    if hoa:
        flags.append(f"HOA ${hoa:,.0f}/mo: check rental caps and room-by-room bans")
    if ptype and re.search(r"condo|co-?op", ptype, re.I):
        flags.append("condo: FHA lends only in approved condo projects")
    if ptype and re.search(r"town", ptype, re.I):
        flags.append("townhome: check association rules on rentals")
    if year_built and year_built < 1978:
        flags.append("built before 1978: lead certificate needed for a rental license")
    if tax_source.startswith("estimated"):
        flags.append("tax estimated from the price; check the county assessment")
    live_r, rent_r = rent_range(live_be, rent_low, rent_high), rent_range(rent_be, rent_low, rent_high)
    if rent_r["short"] and method == "student":
        flags.append(f"as a rental it needs ${rent_be:,.0f}/room to break even, above the market's ${rent_high:,.0f}")
    return {"address": address, "price": price, "beds": beds, "rooms_rented": rooms_rent,
            "rent_low": rent_low, "rent_high": rent_high, "live_range": live_r, "rental_range": rent_r, "town": town,
            "rent_per_room": rent_per_room, "rent_source": rent_source, "tax": tax, "tax_source": tax_source,
            "hoa": hoa, "rate_home": mk["fha"], "rate_rental": mk["inv"], "year": year,
            "rent_ratio": ratio, "breakeven_ratio": be, "target_ratio": strong, "min_ratio": minimum,
            "method": method, "rent_unit": unit[0], "units": unit[1], "cash": cash,
            "live_in": year < cfg["start_year"] + cfg["live_in_years"],
            "rental_cash_flow": rental_cf, "live_in_cash_flow": live_cf,
            "rent_needed_per_room": rent_strong, "max_price_strong": max_price,
            "max_price_fit": max_fit, "max_price_breakeven": max_be,
            "verdict": verdict, "flags": flags}


def ceiling_text(f):
    """Offer ceilings for a scored house: where it stops being a fit, and where it starts losing money."""
    if not f.get("max_price_breakeven"):
        return "no price makes this rent cover the costs"
    parts = [f"fit up to ${f['max_price_fit']:,.0f}" if f.get("max_price_fit") else "never a fit at this rent",
             f"strong fit up to ${f['max_price_strong']:,.0f}" if f.get("max_price_strong") else None,
             f"loses money as a rental above ${f['max_price_breakeven']:,.0f}"]
    return " | ".join(x for x in parts if x)


def print_fit(f):
    head = f"{f['address']} | " if f["address"] else ""
    print(f"{head}${f['price']:,.0f} | {f['beds']} beds ({f['rooms_rented']} rentable) | "
          f"${f['rent_per_room']:,.0f}/room ({f['rent_source']}) | tax ${f['tax']:,.0f}/yr ({f['tax_source']})"
          + (f" | HOA ${f['hoa']:,.0f}/mo" if f["hoa"] else ""))
    if f.get("method") and f["method"] != "student":
        what = {"sober": f"as a sober living home, {f['units']} beds", "family": "rented whole to a family"}[f["method"]]
        print(f"  judged {what} (the plan's method for {f['year']})")
    print(f"  rent ratio {pct(f['rent_ratio'])}/mo vs needed {pct(f['breakeven_ratio'])} break-even, "
          f"{pct(f['min_ratio'])} minimum, {pct(f['target_ratio'])} target "
          f"(rates {pct(f['rate_home'])} home / {pct(f['rate_rental'])} rental, {f['year']})")
    how = " (bought in cash)" if f.get("cash") else ""
    live = (f" | living there with FHA {f['live_in_cash_flow']:+,.0f}/mo"
            if f.get("live_in", True) or f.get("method", "student") == "student" else "")
    print(f"  cash flow: as a rental{how} {f['rental_cash_flow']:+,.0f}/mo{live}")
    lr, rr = f["live_range"], f["rental_range"]
    def charge(r):
        if r["short"]:
            return f"needs ${r['be']:,.0f}/room to break even, above the market"
        return f"charge ${r['min']:,.0f}-${r['max']:,.0f} (break-even ${r['be']:,.0f})"
    print(f"  rent per room: market ${f['rent_low']:,.0f}-${f['rent_high']:,.0f} | living there {charge(lr)} | "
          f"as a rental {charge(rr)}")
    print(f"  most to pay: {ceiling_text(f)}")
    print(f"  to be a strong fit: rent ${f['rent_needed_per_room']:,.0f}/{f.get('rent_unit', 'room')}, "
          f"or price ${f['max_price_strong']:,.0f} or less")
    for fl in f["flags"]:
        print(f"  ! {fl}")
    print(f"  VERDICT: {f['verdict']}")
    print()


# ---------------------------------------------------------------------------
# Plain-text and CSV listing input
# ---------------------------------------------------------------------------
def read_text(path):
    """Read UTF-8, UTF-8 with BOM, or UTF-16 (what Windows PowerShell 5 writes with '>')."""
    if path == "-":
        return sys.stdin.read()
    with open(path, "rb") as fh:
        raw = fh.read()
    if raw.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        return raw.decode("utf-16")
    if raw.startswith(codecs.BOM_UTF8):
        return raw[3:].decode("utf-8", errors="replace")
    return raw.decode("utf-8", errors="replace")


def _num(s):
    return float(s.replace(",", "").replace("$", "").strip())


def parse_listing_text(block):
    """Pull price, beds, tax, HOA, type, year built, distance and address out of free text."""
    t = " ".join(block.split())
    out = {}
    m = re.search(r"(?:list(?:ed|ing)?\s*price|asking|price)\s*(?:is|of|:|=)?\s*\$\s*([\d,]{5,})", t, re.I)
    if not m:
        m = re.search(r"\$\s*([\d,]{6,})(?!\s*(?:/|per)\s*(?:mo|month|yr|year))", t)
    if m:
        out["price"] = _num(m.group(1))
    m = re.search(r"(\d+)\s*(?:bd|bds|beds?|bedrooms?|br)\b", t, re.I) or re.search(r"bedrooms?\s*[:=]?\s*(\d+)", t, re.I)
    if m:
        out["beds"] = int(m.group(1))
    m = (re.search(r"(?:property\s*)?tax(?:es)?\b[^$]{0,40}?\$\s*([\d,]+)(?:\s*(?:/|per)\s*(?:yr|year)|\s*annual|\s*\(?tax year)", t, re.I)
         or re.search(r"property\s*tax(?:es)?[^$]{0,30}\$\s*([\d,]+)", t, re.I))
    if m:
        out["tax"] = _num(m.group(1))
    m = re.search(r"(?:\bhoa\b|condo(?:minium)?\s*(?:fee|dues)|association\s*(?:fee|dues))[^$]{0,30}?\$\s*([\d,]+)"
                  r"\s*(?:/|per\s*)?\s*(mo|month|monthly|yr|year|annual|annually)?", t, re.I)
    if m and not re.search(r"\bno\s+hoa\b|\bhoa\s*[:=]?\s*(?:none|n/a|no)\b", t, re.I):
        v = _num(m.group(1))
        unit = (m.group(2) or "mo").lower()
        out["hoa"] = v / 12 if unit.startswith(("y", "a")) else v
    m = re.search(r"(?:year\s*built|built\s*(?:in)?)\s*[:=]?\s*((?:18|19|20)\d\d)", t, re.I)
    if m:
        out["year_built"] = int(m.group(1))
    kinds = re.findall(r"\b(condo(?:minium)?|co-?op|townho(?:me|use)|row\s*home|single[-\s]*family|duplex|multi[-\s]*family)\b", t, re.I)
    if kinds:
        out["ptype"] = ", ".join(dict.fromkeys(k.lower() for k in kinds))
    m = re.search(r"([\d.]+)\s*(?:mi|mile|miles)\b[^.]{0,40}(?:umd|campus|university|college)", t, re.I) \
        or re.search(r"(?:umd|campus|university|college)[^.]{0,40}?([\d.]+)\s*(?:mi|mile|miles)\b", t, re.I)
    if m:
        out["distance"] = float(m.group(1))
    elif re.search(r"walking distance|walk(?:able)? to (?:campus|umd|the university)|steps (?:from|to) campus", t, re.I):
        out["distance"] = 0.75     # walkable, no mileage given
    m = re.search(r"rent(?:\s*per\s*room)?\s*[:=]\s*\$\s*([\d,]+)", t, re.I)
    if m:
        out["rent_per_room"] = _num(m.group(1))
    m = re.search(r"market\s*range\s*\$\s*([\d,]+)\s*(?:-|\u2013|to)\s*\$\s*([\d,]+)", t, re.I)
    if m:
        out["rent_low"], out["rent_high"] = _num(m.group(1)), _num(m.group(2))
    m = re.search(r"\bTown:\s*([A-Za-z .'-]+?)\s*(?:\||$|\n)", block)
    if m and m.group(1).strip().lower() not in ("unknown", "town unknown"):
        out["town"] = m.group(1).strip()
    if re.search(r"property\s*tax[^\n]*FY\d{4}\s*rate", block, re.I):
        out["tax_computed"] = True
    m = re.search(r"\b\d{2,6}\s+[A-Za-z0-9 .'-]+?\b(?:St|Street|Rd|Road|Ave|Avenue|Dr|Drive|Ln|Lane|Ct|Court|Pl|Place|"
                  r"Ter|Terrace|Way|Blvd|Boulevard|Pkwy|Cir|Circle)\b[^,|]*(?:,\s*[A-Za-z .]+)?(?:,\s*MD\s*\d{5})?", block)
    if m:
        out["address"] = m.group(0).strip()
    return out


def split_listings(text):
    """Listings are separated by a line of --- (or ===). Lines starting with # are notes and are ignored."""
    text = "\n".join(line for line in text.splitlines() if not line.lstrip().startswith("#"))
    parts = re.split(r"\n\s*(?:-{3,}|={3,})\s*(?:\n|$)", text)
    return [p for p in parts if p.strip()]


def fit_text(cfg, text, year=None):
    results = []
    for block in split_listings(text):
        d = parse_listing_text(block)
        if "price" not in d or "beds" not in d:
            print(f"! skipped a listing: could not find {'price' if 'price' not in d else 'beds'}\n"
                  f"  {block.strip()[:120]}...\n")
            continue
        results.append(fit_listing(cfg, d["price"], d["beds"], d.get("rent_per_room"), d.get("tax"),
                                   d.get("hoa", 0.0), year, d.get("distance"), d.get("ptype"),
                                   d.get("year_built"), d.get("address", ""), d.get("town"),
                                   d.get("rent_low"), d.get("rent_high")))
    return results


def fit_csv(cfg, path, year=None):
    """Columns: address, price, beds, and optionally rent_per_room, tax, hoa, distance_mi,
    property_type, year_built (the format the scraper will write)."""
    results = []
    with io.StringIO(read_text(path), newline="") as fh:
        for row in csv.DictReader(fh):
            try:
                price, beds = _num(row["price"]), int(float(row["beds"]))
            except (KeyError, ValueError, TypeError):
                continue
            g = lambda k: (_num(row[k]) if row.get(k) not in (None, "") else None)  # noqa: E731
            results.append(fit_listing(cfg, price, beds, g("rent_per_room"), g("tax"), g("hoa") or 0.0, year,
                                       g("distance_mi"), row.get("property_type"),
                                       int(g("year_built")) if g("year_built") else None, row.get("address", ""),
                                       row.get("town") or None, g("rent_low"), g("rent_high")))
    return results


def report_fits(results):
    order = {"STRONG FIT": 0, "FIT (minimum)": 1, "BREAK-EVEN ONLY": 2, "NO FIT": 3}
    for f in sorted(results, key=lambda f: (order[f["verdict"]], -f["rental_cash_flow"])):
        print_fit(f)
    n = {k: sum(1 for f in results if f["verdict"] == k) for k in order}
    print("Summary: " + ", ".join(f"{v} {k.lower()}" for k, v in n.items()))


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------
def main(argv=None):
    p = argparse.ArgumentParser(description="Rental portfolio planner and listing fitter")
    p.add_argument("--config", help="JSON file with inputs to override")
    p.add_argument("--rates", choices=sorted(RATE_PATHS), help="rate scenario (default: falling)")
    p.add_argument("--set", action="append", default=[], metavar="KEY=VALUE",
                   help="override one input, e.g. --set price0=340000 --set rent_per_room=875")
    p.add_argument("--houses", help="houses.json from assign_house.py: real houses by house number")
    p.add_argument("--actuals", help="actual_costs.csv from actual_cost.py: costs you really paid")
    p.add_argument("--no-live", action="store_true", help="don't look up this week's mortgage rate")
    sub = p.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("plan")
    a.add_argument("--csv")
    a.add_argument("--md")
    a.add_argument("--json")
    sub.add_parser("compare")
    sub.add_parser("ratio")
    fl = sub.add_parser("flip", help="most to offer on a flip")
    fl.add_argument("--arv", type=float, required=True, help="price it sells for once fixed")
    fl.add_argument("--repairs", type=float, required=True)
    fl.add_argument("--price", type=float, help="asking price, to see the profit there")
    s = sub.add_parser("solve")
    s.add_argument("--vary", default="price0")
    s.add_argument("--goal", default="houses_at_retire", choices=sorted(GOALS))
    s.add_argument("--target", type=float, default=12)
    s.add_argument("--lo", type=float, default=150000)
    s.add_argument("--hi", type=float, default=700000)
    s.add_argument("--mode", choices=["max", "min"], default="max",
                   help="max: highest value that still works (price); min: lowest that works (rent)")
    f = sub.add_parser("fit")
    f.add_argument("--price", type=float, required=True)
    f.add_argument("--beds", type=int, required=True)
    f.add_argument("--rent", type=float)
    f.add_argument("--tax", type=float)
    f.add_argument("--hoa", type=float, default=0.0)
    f.add_argument("--distance", type=float)
    f.add_argument("--type")
    f.add_argument("--built", type=int)
    f.add_argument("--year", type=int)
    f.add_argument("--town", help="town for the FY tax rate when --tax isn't given (e.g. 'College Park')")
    ft = sub.add_parser("fittext")
    ft.add_argument("path", help="text file, or - for stdin; separate listings with a line of ---")
    ft.add_argument("--year", type=int)
    fc = sub.add_parser("fitcsv")
    fc.add_argument("path")
    fc.add_argument("--year", type=int)
    # allow --config/--rates/--set before or after the command
    argv = list(sys.argv[1:] if argv is None else argv)
    front, rest, k = [], [], 0
    while k < len(argv):
        tok = argv[k]
        name = tok.split("=", 1)[0]
        if name in ("--config", "--rates", "--set", "--houses", "--actuals", "--no-live"):
            if name == "--no-live":
                front.append(tok)
                k += 1
                continue
            if "=" in tok and name != "--set":
                front.append(tok)
            elif "=" in tok and tok.startswith("--set="):
                front.append(tok)
            else:
                front.extend(argv[k:k + 2])
                k += 1
        else:
            rest.append(tok)
        k += 1
    args = p.parse_args(front + rest)
    overrides = {}
    for item in args.set:
        key, _, val = item.partition("=")
        if key not in DEFAULTS:
            p.error(f"unknown input '{key}'")
        try:
            overrides[key] = json.loads(val)
        except ValueError:
            overrides[key] = val
    cfg = load_cfg(args.config, args.rates, overrides)
    if args.houses:
        cfg["houses"] = load_houses(args.houses)
    if args.actuals:
        cfg["actuals"] = load_actuals(args.actuals)
    for line in prepare(cfg, os.path.dirname(os.path.abspath(__file__)), live=not args.no_live):
        print(line)
    if "rent_per_room" in overrides and cfg.get("rent_band"):
        lo, hi = cfg["rent_band"]
        shift = overrides["rent_per_room"] - cfg["rent_per_room"]
        cfg["rent_band"] = (lo + shift, hi + shift)
    cfg.update(overrides)          # what you type with --set beats the fitted rent and live rate
    if overrides:
        print("Your overrides: " + ", ".join(f"{k}={v}" for k, v in overrides.items()))
    print()

    if args.cmd == "plan":
        acts, rows, s = run(cfg)
        print_plan(cfg, rows, s)
        print("pattern: " + "".join(act_code(a_) for a_ in acts) + "  (L live-in, B buy rental, s save, P payoff, C cash buy)")
        if args.csv:
            write_csv(rows, args.csv)
        if args.md:
            with open(args.md, "w", encoding="utf-8") as fh:
                fh.write(to_markdown(cfg, rows))
        if args.json:
            with open(args.json, "w", encoding="utf-8") as fh:
                json.dump({"actions": acts, "summary": s, "rows": rows}, fh, indent=1)
    elif args.cmd == "compare":
        for name in ("falling", "flat", "rising", "old"):
            _, _, s = run({**cfg, "rates": name})
            print_summary(s, label=f"{name:<8}")
    elif args.cmd == "ratio" and cfg.get("fit_curve", "ideal") == "ideal":
        print("The fit curve by year: the method the plan uses for a purchase that year, and the rent ratio a")
        print("typical house needs (rooms rent / price for students, beds x bed rent / price for sober homes)")
        print(f"{'Year':<6}{'Method':<12}{'Rental':>8}{'Price':>10}{'Break-even':>12}{'Minimum':>9}{'Target':>8}")
        cy, fy = cfg.get("cash_years") or (0, -1), cfg.get("flip_years") or (0, -1)
        for i in range(cfg["end_year"] - cfg["start_year"] + 1):
            Y = cfg["start_year"] + i
            m = method_for_year(cfg, Y)
            cash = cy[0] <= Y <= cy[1]
            price = cfg["price0"] * (1 + cfg["price_growth"]) ** i
            rent = cfg["rent_per_room"] * (1 + cfg["rent_growth"]) ** i
            be, mn, tg = ideal_ratios(dict(cfg, rental_down=1.0) if cash else cfg, price, Y, m, cfg["beds"], rent)
            label = f"{m}, cash" if cash else m
            print(f"{Y:<6}{label:<12}{pct(market(cfg, Y)['inv']):>8}{money(price):>10}{pct(be):>12}{pct(mn):>9}"
                  f"{pct(tg):>8}")
        if fy[0] <= fy[1]:
            print(f"Flips on the side {fy[0]}-{fy[1]}: offer up to {cfg['flip_target_ratio']:.0%} of resale minus repairs "
                  f"(py plan_model.py flip --arv ... --repairs ...)")
    elif args.cmd == "flip":
        o = flip_offer(cfg, args.arv, args.repairs, price=args.price)
        print(f"Resale ${o['arv']:,.0f}, repairs ${o['repairs']:,.0f}")
        print(f"  target offer (all-in {cfg['flip_target_ratio']:.0%} of resale): ${o['offer_target']:,.0f}"
              f" -> profit about ${o['profit_at_target']:,.0f} with hard money")
        print(f"  break-even offer: ${o['offer_breakeven']:,.0f}")
        if o["price"]:
            print(f"  at ${o['price']:,.0f}: profit about ${o['profit_at_price']:,.0f}")
    elif args.cmd == "ratio":
        print(f"{'Year':<6}{'Home':>7}{'Rental':>8}{'Price':>10}{'Break-even':>12}{'Minimum':>9}{'Target':>8}")
        for i in range(cfg["end_year"] - cfg["start_year"] + 1):
            Y = cfg["start_year"] + i
            mk = market(cfg, Y)
            price = cfg["price0"] * (1 + cfg["price_growth"]) ** i
            be = breakeven_ratio(cfg, price, mk["inv"], i)
            print(f"{Y:<6}{pct(mk['home']):>7}{pct(mk['inv']):>8}{money(price):>10}{pct(be):>12}"
                  f"{pct(be * cfg['fit_min']):>9}{pct(be * cfg['fit_strong']):>8}")
    elif args.cmd == "solve":
        v = solve(cfg, args.vary, args.goal, args.target, args.lo, args.hi, mode=args.mode)
        if v is None:
            print(f"No value of {args.vary} between {args.lo:,.0f} and {args.hi:,.0f} meets {args.goal} {args.target:g}")
        else:
            word = "Highest" if args.mode == "max" else "Lowest"
            print(f"{word} {args.vary} that still meets {args.goal} {args.target:g}: {v:,.0f}")
            _, _, s = run({**cfg, args.vary: v})
            print_summary(s, label="  at that value: ")
    elif args.cmd == "fit":
        print_fit(fit_listing(cfg, args.price, args.beds, args.rent, args.tax, args.hoa, args.year,
                              args.distance, args.type, args.built, "", args.town))
    elif args.cmd == "fittext":
        report_fits(fit_text(cfg, read_text(args.path), args.year))
    elif args.cmd == "fitcsv":
        report_fits(fit_csv(cfg, args.path, args.year))


if __name__ == "__main__":
    try:
        main()
    except BrokenPipeError:
        pass
