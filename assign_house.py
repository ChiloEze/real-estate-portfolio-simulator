#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
assign_house.py - put the best house from your latest listing search into the plan as house #N,
then rebuild the doc's year-by-year plan table with your real houses in it.

Keep this file in the same folder as plan_model.py and listing_finder.py. Standard library only.

Windows PowerShell:
  py assign_house.py                  # best listing in your newest found_* file; asks for its house number
  py assign_house.py --rank 2         # use the second-best listing in that file instead
  py assign_house.py --file found_umd_2027-05-02.csv
  py assign_house.py --tax 5900       # the yearly tax bill you looked up (Maryland SDAT) for this house
  py assign_house.py --price 320000   # the price you agreed to pay, instead of the listing price
  py assign_house.py --list           # show your houses and the year the plan buys each one
  py assign_house.py --table          # rebuild the table without adding a house (e.g. with --rates flat)

House numbers are the order you buy in: #1 is your first purchase. At the prompt, Enter takes the next
new number, and typing a number you already used replaces that house.

Every run that changes or rebuilds writes, next to this script:
  houses.json      your houses by number (kept between runs; delete it to start over)
  plan_table.md    the doc's table with your houses in it (attach this in the chat for the doc)
  plan_table.csv   the same years as a spreadsheet
The table also uses the costs you recorded with actual_cost.py (actual_costs.csv). In the table, ~ marks a
projected value; your own numbers show without it. If a file is open in Excel, it saves plan_table_2.* instead.

Property tax: the plan uses the higher of the listed bill and the plan's estimate (price x tax rate),
because the listed bill is often the current owner's older or capped bill and a new owner's usually
goes up. Use --tax with the real figure once you have it.

Options shared with plan_model.py: --rates falling|flat|rising|old, --config my.json, --set key=value
"""
import argparse
import contextlib
import csv
import datetime as dt
import glob
import io
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
try:
    import plan_model as PM
except ImportError:
    sys.exit("assign_house.py needs plan_model.py in the same folder.")

try:
    sys.stdout.reconfigure(errors="replace")
except (AttributeError, ValueError):
    pass

HOUSES_FILE = os.path.join(HERE, "houses.json")
ACTUALS_FILE = os.path.join(HERE, "actual_costs.csv")
VERDICT_ORDER = {"STRONG FIT": 0, "FIT (minimum)": 1, "BREAK-EVEN ONLY": 2, "NO FIT": 3}


# ---------------------------------------------------------------------------
# Saved houses
# ---------------------------------------------------------------------------
def load_houses():
    if not os.path.exists(HOUSES_FILE):
        return {}
    try:
        with open(HOUSES_FILE, encoding="utf-8") as fh:
            data = json.load(fh)
        return {int(k): v for k, v in data.items()}
    except (ValueError, AttributeError) as e:
        sys.exit(f"houses.json can't be read ({e}). Fix it or delete it to start over.")


def save_houses(houses):
    with open(HOUSES_FILE, "w", encoding="utf-8") as fh:
        json.dump({str(k): houses[k] for k in sorted(houses)}, fh, indent=1)


# ---------------------------------------------------------------------------
# Listings from the finder's files
# ---------------------------------------------------------------------------
def newest_found_file():
    files = glob.glob(os.path.join(HERE, "found_*.csv")) + glob.glob(os.path.join(HERE, "found_*.txt"))
    if not files:
        return None
    newest = max(files, key=os.path.getmtime)
    stem = os.path.splitext(newest)[0]
    return stem + ".csv" if os.path.exists(stem + ".csv") else newest  # the CSV has every column


def fnum(v):
    if v is None:
        return None
    s = str(v).replace("$", "").replace(",", "").strip()
    try:
        return float(s) if s else None
    except ValueError:
        return None


def read_listings(path):
    """Listings in the file's order. Works with the finder's .csv or .txt, or pasted text."""
    text = PM.read_text(path)
    out = []
    if path.lower().endswith(".csv"):
        for row in csv.DictReader(text.splitlines()):
            row = {(k or "").strip().lower(): (v or "").strip() for k, v in row.items()}
            price, beds = fnum(row.get("price")), fnum(row.get("beds"))
            if price is None or beds is None:
                continue
            tax_source = row.get("tax_source", "")
            out.append({"address": row.get("address", ""), "price": price, "beds": int(beds),
                        "rent": fnum(row.get("rent_per_room")), "rent_low": fnum(row.get("rent_low")),
                        "rent_high": fnum(row.get("rent_high")), "rent_source": row.get("rent_source", ""),
                        "tax": fnum(row.get("tax")), "tax_source": tax_source,
                        "tax_computed": (tax_source.startswith("FY") or tax_source == "from the file"
                                         or row.get("in_pg") == "no"),
                        # older finder files have only "tax": the owner's last bill
                        "tax_listed": (fnum(row.get("tax_listed")) if "tax_listed" in row
                                       else None if tax_source else fnum(row.get("tax"))),
                        "assessed": fnum(row.get("assessed_value")),
                        "town": row.get("town") or None,
                        "hoa": fnum(row.get("hoa")) or 0.0, "distance": fnum(row.get("distance_mi")),
                        "ptype": row.get("property_type", ""),
                        "built": int(fnum(row.get("year_built"))) if fnum(row.get("year_built")) else None,
                        "url": row.get("url", ""), "mls": row.get("mls", ""),
                        "campus": row.get("campus", ""), "county": row.get("county", ""),
                        "state": row.get("state", ""), "in_pg": row.get("in_pg", ""),
                        "max_unrelated": int(fnum(row.get("max_unrelated"))) if fnum(row.get("max_unrelated")) else None,
                        # find --year: score with that year's curve and method, the way the search did
                        "plan_year": int(fnum(row.get("plan_year"))) if fnum(row.get("plan_year")) else None,
                        "method": row.get("method", "")})
    else:
        for block in PM.split_listings(text):
            d = PM.parse_listing_text(block)
            if "price" not in d or "beds" not in d:
                continue
            link = re.search(r"^\s*Link:\s*(\S+)", block, re.M)
            outside = re.search(r"^\s*In Prince George's County:\s*no\b", block, re.M | re.I)
            limit = re.search(r"^\s*Tenant limit:\s*(\d+)", block, re.M)
            near = re.search(r"miles to campus:\s*([^\n]+)", block)
            mls = re.search(r"\bMLS\s*#?\s*([A-Z0-9]{5,})", block)
            src = re.search(r"Property tax:[^(\n]*\(([^;)\n]*)", block)
            rsrc = re.search(r"Rent per room:[^\n]*?,\s*([^)\n]*)\)", block)
            out.append({"address": d.get("address", ""), "price": d["price"], "beds": int(d["beds"]),
                        "rent": d.get("rent_per_room"), "rent_low": d.get("rent_low"), "rent_high": d.get("rent_high"),
                        "rent_source": rsrc.group(1).strip() if rsrc else "",
                        "tax": d.get("tax"), "tax_computed": bool(d.get("tax_computed") or outside),
                        "tax_source": src.group(1).strip() if src and d.get("tax_computed") else "",
                        "tax_listed": None if d.get("tax_computed") else d.get("tax"), "assessed": None,
                        "town": d.get("town"), "hoa": d.get("hoa", 0.0),
                        "distance": d.get("distance"), "ptype": d.get("ptype", ""),
                        "built": int(d["year_built"]) if d.get("year_built") else None,
                        "url": link.group(1) if link else "", "mls": mls.group(1) if mls else "",
                        "campus": near.group(1).strip() if near else "", "in_pg": "no" if outside else "",
                        "max_unrelated": int(limit.group(1)) if limit else None})
    return out


def score(cfg, L, tax=None):
    if L.get("max_unrelated") and L["max_unrelated"] != cfg["max_unrelated"]:
        cfg = dict(cfg, max_unrelated=L["max_unrelated"])     # that town's tenant limit, from the finder
    return PM.fit_listing(cfg, L["price"], L["beds"], L["rent"], L["tax"] if tax is None else tax,
                          L["hoa"] or 0.0, L.get("plan_year"), L["distance"], L["ptype"], L["built"], L["address"],
                          L.get("town"), L.get("rent_low"), L.get("rent_high"))


def ranked(cfg, listings):
    """Best first, the same order listing_finder.py uses."""
    for L in listings:
        L["fit"] = score(cfg, L)
    return sorted(listings, key=lambda L: (VERDICT_ORDER[L["fit"]["verdict"]], -L["fit"]["rental_cash_flow"]))


def make_record(cfg, L, tax_override, source_file, price_override=None):
    if price_override is not None:
        scale = price_override / L["price"]
        L = {**L, "list_price": L["price"], "price": price_override}
        if L.get("tax_computed") and not L.get("assessed"):
            L["tax"] = L["tax"] * scale          # a price-based estimate moves with the price you pay
        L["fit"] = score(cfg, L)
    town = PM.town_key(L.get("town")) or cfg["plan_jurisdiction"]
    rate = PM.total_tax_rate(town)
    est = L["price"] * rate / 100
    listed = L.get("tax_listed")
    if tax_override is not None:
        tax, note = tax_override, "you entered it"
    elif L.get("tax_computed") and L.get("tax") is not None:
        tax, note = L["tax"], L.get("tax_source") or f"FY{PM.TAX_TABLE['fiscal_year']} {town} rate"
    elif listed is not None and listed >= est:
        tax, note = listed, "from the listing"
    else:
        tax = est
        note = (f"estimate: FY{PM.TAX_TABLE['fiscal_year']} {town} rate {rate:.3f} per $100 x price"
                + ("" if PM.town_key(L.get("town")) else " (town not looked up yet; rerun the finder to get it)")
                + (f"; the listed ${listed:,.0f} is likely the current owner's bill" if listed else ""))
    f_plan = score(cfg, L, tax)
    rent_source = L.get("rent_source") or L["fit"]["rent_source"]
    return {
        "address": L["address"], "price": round(L["price"]),
        "list_price": round(L.get("list_price", L["price"])), "beds": L["beds"],
        "rent_per_room": round(L["fit"]["rent_per_room"]), "rent_low": round(L["fit"]["rent_low"]),
        "rent_high": round(L["fit"]["rent_high"]), "rent_source": rent_source,
        "tax": round(tax), "tax_listed": None if listed is None else round(listed), "tax_note": note,
        "assessed_value": None if not L.get("assessed") else round(L["assessed"]),
        "town": PM.town_key(L.get("town")),
        "hoa": round(L["hoa"] or 0.0), "distance_mi": L["distance"], "year_built": L["built"],
        "property_type": L["ptype"], "verdict_in_search": L["fit"]["verdict"],
        "verdict_with_this_tax": f_plan["verdict"],
        "max_fit_price": round(f_plan.get("max_price_fit") or 0),
        "campus": L.get("campus") or "", "county": L.get("county") or "", "state": L.get("state") or "",
        "max_unrelated": L.get("max_unrelated") or cfg["max_unrelated"],
        "rent_cap": L.get("in_pg") != "no",
        "break_even_price": round(f_plan.get("max_price_breakeven") or 0),
        "rental_cash_flow": round(f_plan["rental_cash_flow"]), "live_in_cash_flow": round(f_plan["live_in_cash_flow"]),
        "url": L["url"], "mls": L["mls"], "found_in": os.path.basename(source_file),
        "saved": dt.date.today().isoformat(),
    }


# ---------------------------------------------------------------------------
# The prompt
# ---------------------------------------------------------------------------
def ask(prompt):
    try:
        return input(prompt)
    except (EOFError, KeyboardInterrupt):
        print("\nNothing changed.")
        sys.exit(0)


def choose_number(houses, address, given=None):
    next_n = max(houses) + 1 if houses else 1
    same = next((n for n, h in houses.items() if PM_key(h["address"]) == PM_key(address)), None)
    default = same if same else next_n
    if same:
        print(f"This address is already house #{same}. Enter updates #{same} with these numbers.")
    if same:
        hint = f"Enter = {same} to update it"
    elif houses:
        last = next_n - 1
        hint = f"Enter = {next_n} for the next new house, or " + ("1" if last == 1 else f"1-{last}") + " to replace one"
    else:
        hint = "Enter = 1, your first purchase"
    while True:
        raw = str(given) if given is not None else ask(f"House number in your plan ({hint}): ").strip()
        given = None
        if raw == "":
            n = default
        else:
            m = re.fullmatch(r"#?\s*(\d+)", raw)
            if not m:
                print("  Type a number, like 1 or 2.")
                continue
            n = int(m.group(1))
        if not 1 <= n <= next_n:
            used = "1" if next_n == 2 else f"1-{next_n - 1}"
            print(f"  Houses are numbered in the order you buy them. Use {used} to replace one, "
                  f"or {next_n} for the next new house." if houses else "  Your first house is 1.")
            continue
        if same and n != same:
            print(f"  {address} is already #{same}. Type {same} to update it, or run with --rank 2 to use the "
                  f"next-best listing.")
            continue
        return n


def PM_key(a):
    return re.sub(r"[^a-z0-9]", "", (a or "").lower())


# ---------------------------------------------------------------------------
# Rebuild the table
# ---------------------------------------------------------------------------
def summary_text(s):
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        PM.print_summary(s)
    return buf.getvalue().strip()


def purchase_of(rows, n, h):
    """(year, loan text) the plan buys house n in, or (None, None)."""
    prefix = f"#{n} {h['address']} ({PM.money(h['price'])}, {h['beds']} bed): "
    for r in rows:
        for k, label in zip(r["bought_n"], r["bought"]):
            if k == n:
                return r["year"], label[len(prefix):] if label.startswith(prefix) else label
    return None, None


def house_line(cfg, rows, n, h, markdown=False):
    year, loan = purchase_of(rows, n, h)
    rooms_out = min(h["beds"], cfg["max_unrelated"])
    method = PM.method_for_year(cfg, year) if cfg.get("strategy") == "hybrid" and year else "student"
    out_txt = ({"sober": f"{PM.sober_beds(cfg, h['beds'])} beds as a sober home once you move out",
                "family": "rented to a family once you move out"}.get(method)
               or f"{rooms_out} rented once you move out")
    rent_where = h.get("rent_source", "")
    dist = f", {h['distance_mi']:.2f} mi from campus" if h.get("distance_mi") is not None else ""
    note = h.get("tax_note", "")
    tax_est = note.startswith(("plan estimate", "estimate")) or ("x price" in note)
    tax = f"property tax {'~' if tax_est else ''}${h['tax']:,.0f} a year ({h.get('tax_note', '')})"
    built = f", built {h['year_built']}" if h.get("year_built") else ""
    hoa = f", HOA ${h['hoa']:,.0f}/mo" if h.get("hoa") else ", no HOA"
    when = (f"Bought in {year}: {loan}." if year else
            f"Not bought in this plan (it buys {rows[-1]['houses']} houses).")
    rent_est = rent_where != "you entered it"
    rent_note = f" ({rent_where})" if rent_where else ""
    band = (f", market ~${h['rent_low']:,.0f}-${h['rent_high']:,.0f}" if h.get("rent_low") and h.get("rent_high") else "")
    where = f", {h['town']}" if h.get("town") else ""
    lp = h.get("list_price", h["price"])
    paid = f" (listed at ${lp:,.0f})" if lp != h["price"] else ""
    text = (f"#{n} {h['address']}: ${h['price']:,.0f}{paid}, {h['beds']} bedrooms ({out_txt}), "
            f"{'~' if rent_est else ''}${h['rent_per_room']:,.0f} a room{band}{rent_note}{dist}{where}, {tax}{hoa}{built}. {when}")
    return ("- " + text) if markdown else text


TABLE_NOTE = ("~ marks a projected value. Numbers without ~ are your own: your houses (houses.json) and the "
              "costs you recorded with actual_cost.py (actual_costs.csv). Total actual cost is every expense: "
              "mortgage interest and mortgage insurance, property tax, insurance, repairs, the capex fund, licenses, "
              "HOA, management, the CPA, the attorney, closing costs, furnishing and refinance fees. Down payments and "
              "loan principal are left out because they become equity. Each year's profit is rent minus total actual "
              "cost plus the houses' rise in value. The two rent columns give the range to charge per room: from the "
              "higher of break-even (that house's costs plus its share of portfolio costs) and the low end of the "
              "local market, up to the market's high end. Once you own more than 5 Prince George's County rental "
              "units (or hold them in an LLC), the county's rent stabilization law limits yearly increases on houses "
              "built before 2000; the rental column then stops at last year's rent plus the allowance.")


def write_safely(path, write):
    """Write a file; if Excel or another program has it open, use the next free name (plan_table_2.csv ...)."""
    stem, ext = os.path.splitext(path)
    for k in range(1, 50):
        p = path if k == 1 else f"{stem}_{k}{ext}"
        try:
            write(p)
            if k > 1:
                print(f"  ! {os.path.basename(path)} is open in another program, so this run saved {os.path.basename(p)}.")
            return p
        except PermissionError:
            continue
    raise PermissionError(f"Close {os.path.basename(path)} in the program that has it open, then run this again.")


def plan_config(cfg, houses):
    return {**cfg, "houses": {str(k): v for k, v in houses.items()}, "actuals": PM.load_actuals(ACTUALS_FILE)}


def build_outputs(cfg, houses, quiet=False):
    plan_cfg = plan_config(cfg, houses)
    acts, rows, s = PM.run(plan_cfg)
    _, _, s0 = PM.run({**cfg, "houses": {}, "actuals": []})
    rates = cfg["rates"] if isinstance(cfg["rates"], str) else "custom"
    n_act = len(plan_cfg["actuals"])
    lines = [f"## Plan table with your houses ({dt.date.today().isoformat()}, rates: {rates})", "",
             summary_text(s) + (f" | {n_act} actual cost{'s' if n_act != 1 else ''} recorded" if n_act else ""), ""]
    lines += [f"- {n}" for n in cfg.get("_notes", [])] + ([""] if cfg.get("_notes") else [])
    if houses:
        lines.append(f"Your houses. Every other house number uses the plan's estimate: "
                     f"~${cfg['price0']:,.0f} in {cfg['start_year']} rising {cfg['price_growth'] * 100:g}% a year, "
                     f"{cfg['beds']} bedrooms, ~${cfg['rent_per_room']:,.0f} a room.")
        lines.append("")
        lines += [house_line(cfg, rows, n, houses[n], markdown=True) for n in sorted(houses)]
        lines.append("")
    lines += [PM.to_markdown(plan_cfg, rows), "", TABLE_NOTE]

    def write_md(p):
        with open(p, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines) + "\n")
    md_path = write_safely(os.path.join(HERE, "plan_table.md"), write_md)
    csv_path = write_safely(os.path.join(HERE, "plan_table.csv"), lambda p: PM.write_csv(rows, p))
    if not quiet:
        print(f"\nWith your numbers: {summary_text(s)}")
        print(f"Plan estimates:    {summary_text(s0)}")
        for n in sorted(houses):
            print("  " + house_line(cfg, rows, n, houses[n]))
        print(f"\nWrote {md_path}\n      {csv_path}")
        print("Attach plan_table.md in the chat to update the table in the doc.")
    return rows


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------
def main(argv=None):
    p = argparse.ArgumentParser(description="Put the best listing into your plan as house #N and rebuild the table")
    p.add_argument("--file", help="a found_*.csv or found_*.txt (default: the newest one in this folder)")
    p.add_argument("--rank", type=int, default=1, help="which listing in the file (1 = best)")
    p.add_argument("--tax", type=float, help="this house's yearly property tax, if you looked it up")
    p.add_argument("--price", type=float, help="the price you agreed to pay (default: the listing price)")
    p.add_argument("--number", type=int, help="house number, to skip the prompt")
    p.add_argument("--list", action="store_true", help="show your houses")
    p.add_argument("--table", action="store_true", help="rebuild plan_table.md without adding a house")
    p.add_argument("--config")
    p.add_argument("--rates", choices=sorted(PM.RATE_PATHS))
    p.add_argument("--set", action="append", default=[], metavar="KEY=VALUE")
    p.add_argument("--no-live", action="store_true", help="don't look up this week's mortgage rate")
    args = p.parse_args(argv)

    overrides = {}
    for item in args.set:
        k, _, v = item.partition("=")
        if k not in PM.DEFAULTS:
            p.error(f"unknown input '{k}'")
        try:
            overrides[k] = json.loads(v)
        except ValueError:
            overrides[k] = v
    cfg = PM.load_cfg(args.config, args.rates, overrides)
    cfg["_notes"] = PM.prepare(cfg, HERE, live=not args.no_live)
    for line in cfg["_notes"]:
        print(line)
    houses = load_houses()

    if args.list:
        if not houses:
            print("No houses saved yet. Run: py assign_house.py")
            return
        _, rows, _ = PM.run(plan_config(cfg, houses))
        for n in sorted(houses):
            print(house_line(cfg, rows, n, houses[n]))
        return
    if args.table:
        build_outputs(cfg, houses)
        return

    path = args.file or newest_found_file()
    if not path:
        sys.exit("No found_*.csv or found_*.txt here. Run listing_finder.py first, or use --file.")
    if args.file and not os.path.exists(path) and os.path.exists(os.path.join(HERE, path)):
        path = os.path.join(HERE, path)
    if not os.path.exists(path):
        sys.exit(f"Can't find {path}")
    found = read_listings(path)
    if found and all(L.get("method") == "flip" for L in found):
        sys.exit(f"{os.path.basename(path)} is a flip search. Flips aren't houses you keep, so they don't go in the plan.")
    listings = ranked(cfg, found)
    if not listings:
        sys.exit(f"No listings with a price and bedrooms in {path}")
    if not 1 <= args.rank <= len(listings):
        sys.exit(f"--rank must be 1-{len(listings)} for this file")
    if houses:
        print("Your houses so far: " + "; ".join(f"#{n} {houses[n]['address']} (${houses[n]['price']:,.0f})"
                                                 for n in sorted(houses)))
    else:
        print("Your houses so far: none")
    i = args.rank - 1
    while True:
        L = listings[i]
        rec = make_record(cfg, L, args.tax, path, args.price)
        word = "Best listing" if i == 0 else f"Listing #{i + 1} of {len(listings)}"
        print(f"\n{word} in {os.path.basename(path)}:")
        print(f"  {rec['address']}" + (f" ({rec['town']})" if rec.get("town") else "")
              + (f" | near {rec['campus']}" if rec.get("campus") else ""))
        dist = f" | {rec['distance_mi']:.2f} mi" if rec["distance_mi"] is not None else ""
        paid = (f" (you pay ${rec['price']:,.0f})" if rec["price"] != rec["list_price"] else "")
        top = (f" (max fit ${rec['max_fit_price']:,.0f})" if rec.get("max_fit_price") else " (no fit at any price)")
        print(f"  ${rec['list_price']:,.0f}{paid}{top} | {rec['beds']} bed{dist} | ${rec['rent_per_room']:,.0f}/room | "
              f"in the search: {rec['verdict_in_search']}")
        print(f"  Tax the plan uses: ${rec['tax']:,.0f}/yr ({rec['tax_note']})")
        print(f"  For the plan it is {rec['verdict_with_this_tax']}: {rec['rental_cash_flow']:+,}/mo as a rental, "
              f"{rec['live_in_cash_flow']:+,}/mo living there")
        if rec["verdict_with_this_tax"] not in ("BREAK-EVEN ONLY", "NO FIT") or args.number is not None:
            break
        ans = ask(f"This house is {rec['verdict_with_this_tax']} for the plan. "
                  f"Add it anyway? (y = add it, Enter = show the next one, q = stop): ").strip().lower()
        if ans in ("y", "yes"):
            break
        if ans in ("q", "quit", "stop"):
            print("Nothing changed.")
            return
        i += 1
        if i >= len(listings):
            print("\nThat was the last listing in this file, and none is a fit for the plan. Nothing changed.")
            return

    n = choose_number(houses, rec["address"], args.number)
    old = houses.get(n)
    houses[n] = rec
    save_houses(houses)
    if old and PM_key(old["address"]) != PM_key(rec["address"]):
        print(f"Replaced #{n} ({old['address']}) with {rec['address']}.")
    elif old:
        print(f"Updated #{n} {rec['address']}.")
    else:
        print(f"Saved {rec['address']} as house #{n}.")
    build_outputs(cfg, houses)


if __name__ == "__main__":
    try:
        main()
    except BrokenPipeError:
        pass
