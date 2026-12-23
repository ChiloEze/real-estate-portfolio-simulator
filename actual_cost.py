#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
actual_cost.py - record what something really cost (or the rent you really collected). The plan table
then uses your number instead of its estimate, so total actual cost, cash flow and profit change with it.

Keep this file in the same folder as plan_model.py and assign_house.py. Standard library only.

Windows PowerShell:
  py actual_cost.py             # asks what it was, which house, which year and how much
  py actual_cost.py --list      # everything you've recorded
  py actual_cost.py --table     # rebuild plan_table.md without recording anything
  py actual_cost.py --cost insurance --house 1 --year 2027 --amount 2410     # same thing without the questions
  py actual_cost.py --cost price --house 1 --amount 357000                     # the price you negotiated

What you can record:
  each house, each year:  tax, insurance, hoa, repairs, capex, licenses, rent (what you collected)
                          (leave the house blank to enter all your houses together for that year)
  each house, once:       price (what you agreed to pay), closing (closing costs + inspection), furnishing,
                          rate (your mortgage rate, e.g. 6.875)
  the whole portfolio:    umbrella, management, cpa, attorney

How it is used:
  - Your number replaces the plan's estimate for that year, or for that house's purchase.
  - Tax, insurance and HOA for a house also become that house's new starting point: later years grow from them.
  - Recording the same cost, house and year again replaces the old entry.
  - A price changes the house in houses.json (the listing price stays as list_price). A tax estimated from the
    price moves with it, and the house's fit is scored again at the new price.
  - In the table, ~ marks a projected value; your numbers show without it.
Everything is saved in actual_costs.csv. It opens in Excel and you can edit it there; close it before running a tool.

Options shared with plan_model.py: --rates falling|flat|rising|old, --config my.json, --set key=value
"""
import argparse
import csv
import datetime as dt
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
try:
    import plan_model as PM
    import assign_house as AH
except ImportError as e:
    sys.exit(f"actual_cost.py needs plan_model.py and assign_house.py in the same folder ({e}).")

try:
    sys.stdout.reconfigure(errors="replace")
except (AttributeError, ValueError):
    pass

FIELDS = ["year", "cost", "house", "amount", "note", "saved"]
WORDS = {
    "tax": "property tax", "insurance": "insurance policy", "hoa": "HOA dues", "repairs": "repairs",
    "capex": "big replacements (roof, furnace, appliances)", "licenses": "rental license, lead certificate, inspections",
    "rent": "rent you collected", "closing": "closing costs + inspection", "furnishing": "furnishing",
    "rate": "mortgage rate", "umbrella": "umbrella policy", "management": "property management", "cpa": "CPA",
    "attorney": "attorney", "price": "purchase price",
}
PRICE_WORDS = ("price", "purchase price", "sale price", "negotiated price", "agreed price", "offer", "offer price")


def cost_key(raw):
    """The cost a word means: one of plan_model's costs, or price."""
    raw = (raw or "").strip().lower()
    return "price" if raw in PRICE_WORDS else PM.COST_ALIASES.get(raw)


def once_per_house(cost):
    return cost in PM.AT_PURCHASE or cost == "price"


# ---------------------------------------------------------------------------
# actual_costs.csv
# ---------------------------------------------------------------------------
def read_entries():
    if not os.path.exists(AH.ACTUALS_FILE):
        return []
    out = []
    for r in csv.DictReader(PM.read_text(AH.ACTUALS_FILE).splitlines()):
        r = {(k or "").strip().lower(): (v or "").strip() for k, v in r.items()}
        if r.get("cost"):
            out.append({k: r.get(k, "") for k in FIELDS})
    return out


def write_entries(entries):
    def key(e):
        return (int(e["year"]) if e["year"] else 0, e["cost"], int(e["house"]) if e["house"] else 0)
    entries = sorted(entries, key=key)
    try:
        with open(AH.ACTUALS_FILE, "w", newline="", encoding="utf-8-sig") as fh:  # BOM so Excel opens it cleanly
            w = csv.DictWriter(fh, fieldnames=FIELDS)
            w.writeheader()
            w.writerows(entries)
    except PermissionError:
        sys.exit("actual_costs.csv is open in another program (Excel?). Close it and run this again. Nothing was saved.")


def same_slot(a, b):
    """Two entries for the same thing: the newer one replaces the older."""
    if a["cost"] != b["cost"] or a["house"] != b["house"]:
        return False
    if once_per_house(a["cost"]) and a["house"]:
        return True                       # once per house
    return a["year"] == b["year"]


def describe(e):
    what = WORDS.get(e["cost"], e["cost"])
    who = f"house #{e['house']}" if e["house"] else ("all houses" if e["cost"] in PM.HOUSE_YEARLY or e["cost"] in ("closing", "furnishing") else "portfolio")
    when = f"{e['year']} " if e["year"] else ""
    amt = f"{float(e['amount']):g}%" if e["cost"] == "rate" else f"${float(e['amount']):,.0f}"
    return f"{when}{what}, {who}: {amt}"


# ---------------------------------------------------------------------------
# The questions
# ---------------------------------------------------------------------------
def ask(prompt):
    return AH.ask(prompt)


def parse_amount(raw, rate=False, price=False):
    v = PM._amount(raw)
    if v is None or v < 0:
        return None
    if rate and not (1 <= v <= 20):
        return None
    if price and v < 10000:
        return None
    return v


def plan_numbers(cfg, houses):
    acts, rows, s = PM.run(AH.plan_config(cfg, houses))
    bought_in = {n: r["year"] for r in rows for n in r["bought_n"]}
    return rows, s, bought_in


def estimate_for(rows, cost, house, year, bought_in):
    """What the plan currently has for this slot (to show next to the question)."""
    if cost in PM.AT_PURCHASE and house:
        y = bought_in.get(house)
        r = next((r for r in rows if r["year"] == y), None)
        p = (r or {}).get("purchases", {}).get(house)
        if not p:
            return None
        return p["rate"] * 100 if cost == "rate" else p[cost]
    r = next((r for r in rows if r["year"] == year), None)
    if not r:
        return None
    if house:
        return r.get("per_house", {}).get(house, {}).get(cost)
    field = {"management": "mgmt", "insurance": "insurance"}.get(cost, cost)
    if cost == "insurance":
        return r["insurance"] - r["umbrella"]
    return r.get(field)


def interview(cfg, houses, rows, bought_in, given):
    first, last = cfg["start_year"], cfg["end_year"]
    this_year = min(max(dt.date.today().year, first), last)

    cost = given.cost
    while cost is None:
        print("What are you recording?")
        print("  each house, each year: tax, insurance, hoa, repairs, capex, licenses, rent")
        print("  each house, once:      price, closing, furnishing, rate")
        print("  whole portfolio:       umbrella, management, cpa, attorney")
        raw = ask("Type one: ").strip().lower()
        cost = cost_key(raw)
        if not cost:
            print(f"  '{raw}' isn't one of those.")
    cost = cost_key(cost) or cost
    needs_house = cost in ("rate", "price")

    house = given.house
    if cost in PM.PORTFOLIO:
        house = None
    elif house is None and given.cost is None:
        if not houses:
            if needs_house:
                sys.exit(f"Add the house first with assign_house.py; a {WORDS[cost]} belongs to one house.")
            print("You have no houses in houses.json yet, so this counts for all houses that year.")
        else:
            nums = ", ".join(f"#{n} {houses[n]['address'].split(',')[0]}" for n in sorted(houses))
            blank = "" if needs_house else ", or Enter for all houses together"
            while True:
                raw = ask(f"Which house? ({nums}{blank}): ").strip().lstrip("#")
                if raw == "" and not needs_house:
                    house = None
                    break
                if raw.isdigit() and int(raw) in houses:
                    house = int(raw)
                    break
                print("  Type the house number" + ("" if needs_house else ", or press Enter") + ".")
    if house is not None and house not in houses:
        sys.exit(f"House #{house} isn't one of your houses yet. Add it with assign_house.py first.")
    if needs_house and house is None:
        sys.exit(f"A {WORDS[cost]} needs a house number.")

    year = given.year
    once = once_per_house(cost) and house is not None
    if once and cost == "price":
        year = None
        if house in bought_in:
            print(f"  Applies to house #{house}'s purchase ({bought_in[house]} in the plan).")
    elif once:
        year = None
        if house not in bought_in:
            sys.exit(f"The plan doesn't buy house #{house}, so there's nothing to apply this to.")
        print(f"  Applies to house #{house}'s purchase ({bought_in[house]} in the plan).")
    else:
        earliest = bought_in.get(house, first) if house else first
        while year is None:
            raw = ask(f"Which year? (Enter = {max(this_year, earliest)}): ").strip()
            y = max(this_year, earliest) if raw == "" else (int(raw) if raw.isdigit() else None)
            if y is None or not earliest <= y <= last:
                print(f"  Type a year from {earliest} to {last}.")
                continue
            year = y
        if house and year < bought_in.get(house, first):
            sys.exit(f"The plan buys house #{house} in {bought_in[house]}; use that year or later.")

    if cost == "price":
        h = houses[house]
        lp = h.get("list_price", h["price"])
        est_txt = f" (now ${h['price']:,.0f}" + (f", listed at ${lp:,.0f}" if lp != h["price"] else ", the listing price") + ")"
    else:
        est = estimate_for(rows, cost, house, year, bought_in)
        est_txt = ""
        if est is not None:
            est_txt = f" (the plan has ~{est:.3f}%)" if cost == "rate" else f" (the plan has ~${est:,.0f})"
    amount = given.amount
    if amount is not None and parse_amount(str(amount), rate=cost == "rate", price=cost == "price") is None:
        sys.exit("A price needs to be at least $10,000, in dollars (like 357000)." if cost == "price"
                 else "That amount doesn't work here.")
    while amount is None:
        unit = ("Rate, like 6.875" if cost == "rate" else "Price you agreed to, in dollars" if cost == "price"
                else "Amount for the whole year, in dollars" if year else "Amount, in dollars")
        raw = ask(f"{unit}{est_txt}: ")
        amount = parse_amount(raw, rate=cost == "rate", price=cost == "price")
        if amount is None:
            print("  Type a number" + (" between 1 and 20" if cost == "rate" else " of at least 10000" if cost == "price"
                                       else "") + ".")
    return {"year": str(year) if year else "", "cost": cost, "house": str(house) if house else "",
            "amount": f"{amount:g}" if cost == "rate" else f"{amount:.2f}".rstrip("0").rstrip("."),
            "note": given.note or "", "saved": dt.date.today().isoformat()}


# ---------------------------------------------------------------------------
# A negotiated price: it changes the house itself (houses.json)
# ---------------------------------------------------------------------------
def apply_price(cfg, houses, n, price, year=None):
    """Put the price you agreed to on house n, move a price-based tax estimate with it, and score it again."""
    h = dict(houses[n])
    old = float(h["price"])
    h.setdefault("list_price", round(old))
    note = h.get("tax_note") or ""
    tax_old = h.get("tax")
    if tax_old is not None and "x price" in note and not h.get("assessed_value"):
        h["tax"] = round(float(tax_old) * price / old)   # a price-based estimate moves with the price you pay
    h["price"] = round(price)
    h["price_note"] = f"you entered it {dt.date.today().isoformat()}"
    L = {"price": h["price"], "beds": int(h["beds"]), "rent": float(h["rent_per_room"]), "tax": float(h["tax"]),
         "hoa": float(h.get("hoa") or 0), "distance": h.get("distance_mi"), "ptype": h.get("property_type"),
         "built": h.get("year_built"), "address": h.get("address", ""), "town": h.get("town"),
         "rent_low": h.get("rent_low"), "rent_high": h.get("rent_high"), "max_unrelated": h.get("max_unrelated"),
         "plan_year": year}                         # judged with the curve for the year the plan buys it
    f = AH.score(cfg, L)
    h.update(verdict_with_this_tax=f["verdict"], max_fit_price=round(f.get("max_price_fit") or 0),
             break_even_price=round(f.get("max_price_breakeven") or 0),
             rental_cash_flow=round(f["rental_cash_flow"]), live_in_cash_flow=round(f["live_in_cash_flow"]))
    houses[n] = h
    AH.save_houses(houses)
    lp = h["list_price"]
    print(f"House #{n} {h['address']}: price ${old:,.0f} -> ${price:,.0f}"
          + (f" (listed at ${lp:,.0f})" if lp != price else " (the listing price)"))
    if tax_old is not None and h["tax"] != tax_old:
        print(f"  property tax estimate ${tax_old:,.0f} -> ${h['tax']:,.0f} a year (price x the town's rate; "
              f"record the real bill with --cost tax)")
    print(f"  for the plan it is now {h['verdict_with_this_tax']}: {h['rental_cash_flow']:+,}/mo as a rental, "
          f"{h['live_in_cash_flow']:+,}/mo living there (fit up to ${h['max_fit_price']:,.0f})")
    return h


def print_change(cfg, year, rows, new_rows, s_before, s_after):
    m = PM.money
    before = next((r for r in rows if r["year"] == year), None) if year else None
    after = next((r for r in new_rows if r["year"] == year), None) if year else None
    if before and after:
        print(f"{year}: you front {m(before['front'])} -> {m(after['front'])}, total actual cost "
              f"{m(before['total_cost'])} -> {m(after['total_cost'])}, profit {m(before['profit'])} -> {m(after['profit'])}")
    print(f"Whole plan: you front {m(s_before['fronted'])} -> {m(s_after['fronted'])}, total profit "
          f"{m(s_before['profit'])} -> {m(s_after['profit'])}, net worth in {new_rows[-1]['year']} "
          f"{m(s_before['net_worth_end'])} -> {m(s_after['net_worth_end'])}")
    print("Rebuilt plan_table.md and plan_table.csv. Attach plan_table.md in the chat to update the doc.")


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------
def main(argv=None):
    p = argparse.ArgumentParser(description="Record what something really cost, then rebuild the plan table")
    p.add_argument("--cost", help="tax, insurance, hoa, repairs, capex, licenses, rent, price, closing, furnishing, "
                                  "rate, umbrella, management, cpa, attorney")
    p.add_argument("--house", type=int)
    p.add_argument("--year", type=int)
    p.add_argument("--amount", type=float, help="dollars (a price like 357000), or a rate like 6.875")
    p.add_argument("--note", help="anything you want to remember about it")
    p.add_argument("--list", action="store_true", help="show what you've recorded")
    p.add_argument("--table", action="store_true", help="rebuild plan_table.md without recording anything")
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
    houses = AH.load_houses()
    entries = read_entries()

    if args.list:
        for n in sorted(houses):
            h = houses[n]
            lp = h.get("list_price", h["price"])
            print(f"  house #{n} {h['address']}: price ${h['price']:,.0f}"
                  + (f" (listed at ${lp:,.0f})" if lp != h["price"] else " (the listing price)"))
        if not entries:
            print("No costs recorded yet. Run: py actual_cost.py")
        for e in entries:
            print("  " + describe(e) + (f"  ({e['note']})" if e.get("note") else ""))
        return
    if args.table:
        AH.build_outputs(cfg, houses)
        return
    if args.cost and cost_key(args.cost) is None:
        p.error(f"unknown cost '{args.cost}'")
    if args.cost:
        args.cost = cost_key(args.cost)

    rows, s_before, bought_in = plan_numbers(cfg, houses)
    entry = interview(cfg, houses, rows, bought_in, args)
    if entry["cost"] == "price":
        n = int(entry["house"])
        apply_price(cfg, houses, n, float(entry["amount"]), bought_in.get(n))
        new_rows = AH.build_outputs(cfg, houses, quiet=True)
        print_change(cfg, bought_in.get(n), rows, new_rows, s_before, PM.summarize(cfg, new_rows))
        return
    old = [e for e in entries if same_slot(e, entry)]
    entries = [e for e in entries if not same_slot(e, entry)] + [entry]
    write_entries(entries)
    print(("Replaced " + describe(old[-1]) + "\nwith     " if old else "Saved ") + describe(entry))

    year = int(entry["year"]) if entry["year"] else bought_in.get(int(entry["house"]))
    new_rows = AH.build_outputs(cfg, houses, quiet=True)
    print_change(cfg, year, rows, new_rows, s_before, PM.summarize(cfg, new_rows))


if __name__ == "__main__":
    try:
        main()
    except BrokenPipeError:
        pass
