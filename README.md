# Returns Spike Monitor

A weekly, product-level returns monitor built on the public **UCI Online Retail II** dataset
(UK online retailer, Dec 2009 – Dec 2011, 1,067,371 raw lines). It sets a baseline, defines a
spike, flags product-weeks, drills into each flag, and routes it to the right team, with an
interactive web dashboard and a Power BI report on top.

**Main finding:** 793 of 858 flags (92%) came from a single customer returning most of one
product in one week. These look like account-level events (bulk reversals or cancellations)
rather than product defects, so the monitor routes alerts to an account queue or a product queue
(details under [Results](#results)).

![Web dashboard](docs/dashboard.png)

## Quick start

Needs Python 3.10+. Commands are for Windows PowerShell; on macOS/Linux use `.venv/bin/python`.

```powershell
py -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt

.venv\Scripts\python src/fetch_data.py data                         # download + convert (a few minutes)
.venv\Scripts\python src/monitor.py data/online_retail_ii.csv output # analysis -> output/
.venv\Scripts\python src/export_powerbi.py data/online_retail_ii.csv powerbi   # star-schema CSVs
.venv\Scripts\python src/build_dashboard_data.py powerbi dashboard/data.js     # web dashboard data
.venv\Scripts\python src/build_pbip.py powerbi powerbi-project                 # Power BI project
```

| Step | Writes |
|---|---|
| `fetch_data.py` | `data/raw/online_retail_II.xlsx`, `data/online_retail_ii.csv` (not committed) |
| `monitor.py` | `output/`: `returns_monitor.xlsx` (Summary, Anomaly log, Top contributors, Weekly platform, By country, Parameters), `anomaly_log.csv` (one row per flag, with its queue), `summary.csv`, two charts |
| `export_powerbi.py` | `powerbi/*.csv`: five tables for the star schema (not committed) |
| `build_dashboard_data.py` | `dashboard/data.js` |
| `build_pbip.py` | `powerbi-project/` (PBIR report + TMDL model) |

## Dashboards

**Web dashboard** (`dashboard/`, plain HTML + SVG, no dependencies). Serve the folder, for example
`py -m http.server -d dashboard 8000`, and open http://127.0.0.1:8000. It has:
- KPIs: return rate, units, flags, repeat offenders, excess units.
- A weekly return rate against the platform baseline.
- Weekly flags stacked by queue.
- Top 10 contributors.
- A country × cohort heatmap.
- A sortable, searchable anomaly log. Clicking a row drills into that product's rate against its
  own baseline, its returns by country and cohort, and a queue-specific explanation.
- Filters for period, country, cohort and queue.

**Power BI** (`powerbi-project/ReturnsMonitor.pbip`). The model has five tables in a star schema
(`fact_sales`, `fact_product_week`, `anomaly_log`, `dim_product`, `dim_week`) and 14 DAX measures,
including week-on-week change and a year-aware repeat-offender count. The report has three pages:
Monitor, Anomalies and Drill-down. To open it:
1. Run the quick-start steps. `build_pbip.py` points the `DataFolder` parameter at your `powerbi/`
   folder; the committed copy holds a placeholder path, because Power Query has no relative paths.
2. Open the `.pbip` in Power BI Desktop and click **Refresh**. The project ships without cached data.

The Country slicer deliberately does not filter the flag visuals: flags are computed per product
per week, across all countries, and those visuals say so in their titles.

## Method

| Step | What it does |
|---|---|
| Clean | Drop duplicates, non-product codes (postage, fees, adjustments) and zero prices. 1,067,371 → 1,021,130 lines. |
| Return definition | A credit-note line: invoice starts with `C` and quantity < 0. |
| Platform baseline | Returned units ÷ sold units over 2 years = **4.18%** (3.65% by value). |
| Product baseline | Each product's return rate over the **previous 8 weeks**. It excludes the week being tested, so a spike cannot inflate its own baseline. It is shrunk toward the platform rate with a 500-unit prior, so sparse products don't get extreme baselines. |
| Spike rule | Flag a product-week if all of these hold: binomial z ≥ 3, ≥ 20 returned units above expected, rate ≥ 2× baseline, ≥ 50 units sold that week, ≥ 200 units in the baseline window. |
| Drill-down | Per flag: returning customers, share from the top customer, top country, and the number of high-return customers (top 5% return rate among customers with ≥ 5 orders). |
| Queue | **Account-level**: ≥ 80% of the week's returns from one customer. **Product-level**: ≥ 3 returning customers and the top customer below 50%. Anything else: **Needs review**. Thresholds are constants at the top of `monitor.py`. |

Why a z-score and not a fixed "return % > X" rule? A product selling 10 units with 3 returns
(30%) is noise; one selling 1,000 with 300 returns is a real problem. The z-score scales the
threshold with volume.

## Results

From the run on 2026-12-29 (`output/summary.csv`):

```
clean transaction lines                          1,021,130
products / customers / weeks                     4,722 / 5,875 / 104
platform return rate, units %                    4.18
product-weeks tested / flagged                   38,392 / 858
distinct products flagged                        505
products with repeat anomalies (>= 2 weeks)      184
flagged excess as % of all returned units        40.8
flags with >= 80% of returns from one customer   793
flags by queue: account / product / needs review 793 / 9 / 56
```

The naive spike rule is dominated by one pattern: **793 of 858 flags (92.4%), carrying 97.5% of
the excess returned units, came from a single customer** returning most of one product in one
week. These look like bulk wholesale reversals, not product defects. So the monitor routes flags
to two queues:

1. **Account-level queue (793 flags):** investigate the account: a cancelled bulk order, a B2B
   dispute, or a possible serial returner.
2. **Product-level queue (9 flags):** investigate the product: listing, quality or size
   information. Only **9 product-weeks across 4 products** qualified. Two products account for
   most of them: *REGENCY CAKESTAND 3 TIER* (flagged in 11 weeks, 4 of them in the product queue;
   for example 36.9% against a 4.0% baseline from 11 customers in the week of 2010-07-12) and
   *BAKING SET 9 PIECE RETROSPOT* (5 flagged weeks, 3 in the product queue).

The remaining 56 flags fall between the two rules and go to **Needs review**.

## Limitations

- The dataset is a **B2B-heavy wholesaler**, not a consumer fashion marketplace. Many customers
  are shops buying in bulk, which is why account-level reversals dominate.
- `C` invoices mix **cancellations and returns**; the data cannot separate them.
- Returns are not linked to their original sale, so the weekly rate is a same-week proxy
  (returned ÷ sold that week). It can exceed 100%: *ROTATING SILVER ANGELS T-LIGHT HLDR* shows
  9,360 returned against 931 sold in the week of 2010-11-29.
- There are no brand, return-reason, pincode, payment-mode or warehouse fields. Product stands in
  for brand and country for city. A marketplace version would split by return reason first.
- Thresholds were set by judgement, not tuned against labelled incidents. With no ground truth,
  precision and recall cannot be measured here.
- Weekly, not daily: daily counts per product are too sparse in this data.

## Design notes

- **Why does the trailing baseline exclude the current week?** Otherwise the spike inflates its
  own baseline and hides itself.
- **Why shrinkage?** A product with 20 sales and 0 returns would have a 0% baseline, and any single
  return would look infinitely abnormal. Blending with the platform rate stabilises it.
- **Alternatives considered:**
  - A fixed % threshold: rejected because it ignores volume.
  - A global z-score across all products: rejected because some products always return more.
  - An ML anomaly model: rejected because there are no labels to validate it, and it is harder to
    explain to the team that acts on the alerts.
- **Choosing thresholds in production:** trade the alert volume a team can handle against misses,
  and tune on past incidents.
- **Measuring a fix:** compare the return rate of products that got an intervention, before and
  after, against a comparable group that didn't.

## Repository layout

```
src/              fetch_data.py, monitor.py, export_powerbi.py, build_dashboard_data.py, build_pbip.py
output/           analysis outputs (committed so results are visible without running anything)
dashboard/        web dashboard (index.html + generated data.js)
powerbi-project/  Power BI project (PBIR + TMDL), generated by build_pbip.py
assets/           Power BI base theme (Fluent2-CY26SU10, the default theme Power BI Desktop ships)
docs/             screenshot
```

## Data and licence

Data: Chen, D. (2012). *Online Retail II* [Dataset]. UCI Machine Learning Repository.
https://doi.org/10.24432/C5CG6D. Licensed under
[CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). The raw data is not redistributed
here; `src/fetch_data.py` downloads it from UCI. The committed outputs are aggregates derived from it.

Code: MIT, see [LICENSE](LICENSE).
