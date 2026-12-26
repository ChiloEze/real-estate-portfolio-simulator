# Real Estate Portfolio Simulator

A Python model of a student's real estate plan from 2027 to 2070: buy a house near campus, live in it while renting
rooms, repeat, then grow a rental portfolio. It answers two questions:

1. **Which strategy makes the most cash flow over time?** Rooms to students, whole-house family rentals,
   sober living homes, flipping, or a mix.
2. **Does this listing fit the plan?** It scores real for-sale houses against the curve for a chosen year.

Built with AI-assisted development (Claude). The modeling choices, assumptions and testing are explained below.

## Watch the tour

[▶ 80-second video walkthrough](https://github.com/ChiloEze/real-estate-portfolio-simulator/raw/main/docs/tour.mp4): the strategy dashboard, a live listing search, the search builder and the flip calculator.

## Interactive tools

Open these in a browser; nothing to install.

| Tool | What it does |
|---|---|
| [Most cash flow by method, 2027-2060](https://chiloeze.github.io/real-estate-portfolio-simulator/tools/cash-flow-by-method.html) | The strategy search: cash flow, net worth and fit curves for each method, the best combined plan, and its year-by-year actions |
| [House search builder](https://chiloeze.github.io/real-estate-portfolio-simulator/tools/house-search-builder.html) | Pick a year of the plan and how to judge houses, or run a plain home search; it writes the `listing_finder.py` commands |
| [Flip calculator with an equity partner](https://chiloeze.github.io/real-estate-portfolio-simulator/tools/flip-calculator.html) | Partner's cash, hard-money loan, profit split and break-even sale price for one flip |

![Cash flow by method](docs/cash-flow-dashboard.png)

![House search builder](docs/house-search-builder.png)

## How it works

**Year-by-year simulation (`plan_model.py`).** Each year the model decides whether to buy (FHA live-in,
conventional, DSCR or cash), save, or pay down loans. It tracks mortgages, mortgage insurance, refinancing,
a cash reserve sized to the portfolio, property tax, insurance, repairs, capital reserves, licenses, management,
and retirement spending. Houses keep their own loan, tax and rent history.

**Strategy search.** Each strategy has its own rent and cost model (for example, sober living: shared-bed rent,
vacancy, a free mentor bed, an operator, utilities and liability insurance). I ran 576 combinations of
methods, switch years and flipping windows and ranked them by total cash flow from 2027 to 2060.

**Fit curves.** For each year and method, the model finds the rent-to-price ratio at which a house breaks even,
and the ratio at which its cash return matches that year's mortgage rate. A listing between the two is a fit.

**Listing screener (`listing_finder.py`).** Pulls for-sale listings from the RentCast API, estimates rent from a
fit of local rentals by distance and bedrooms, applies the town's property tax rate, and prints only the houses
that fit the chosen year's curve. It never scrapes sites whose terms forbid it.

**Tracking reality (`assign_house.py`, `actual_cost.py`).** Real houses and the costs actually paid replace the
estimates, and the plan is rebuilt as a spreadsheet.

## What I learned

- Room rentals at today's rent-to-price ratios (about 1.1% a month) barely self-fund new purchases.
- Sober living only works at 9-10 beds a house, and local zoning limits unrelated residents, so permits
  decide the strategy more than the math does.
- Flipping first and renting later lost to renting first with flips on the side in every combination tested.
- The few years of living in each house (house hacking) carry the plan: they need the least cash per house.

## Try it

Standard library only, Python 3.8+.

```
py plan_model.py plan                      # the plan, year by year
py plan_model.py ratio                     # fit curve for each year
$env:RENTCAST_API_KEY = Read-Host "Key"    # free key from rentcast.io
py listing_finder.py find --year 2029      # listings that fit that year's curve
py listing_finder.py search --near "Towson, MD" --max-price 400000 --min-beds 3 --built-after 1990   # any home: monthly cost + resale rating
```

## Limits

Projections, not predictions: rents, rates, vacancy and zoning approval are assumptions, and every number
should be checked against real quotes before buying anything.
