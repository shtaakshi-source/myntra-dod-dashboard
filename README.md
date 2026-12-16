# Myntra DOD sales dashboard – Nat Habit

A daily-refreshed dashboard for Myntra: monthly target phased by traffic into
day-on-day (DOD) targets, actuals from the Seller Orders Report, cumulative delta,
and a SKU × day grid coloured against planned DRR. Every month's data is kept.

Open `docs/index.html` in a browser, or publish it with GitHub Pages (below).

## Daily update (2 minutes)

1. Download the Myntra **Seller Orders Report** (month-to-date).
2. Drop the CSV in `inputs/sales_reports/`.
3. Run:

```bash
pip install -r requirements.txt     # first time only
python update_dashboard.py          # uses the newest CSV in inputs/sales_reports/
python update_dashboard.py --push   # same, then commits and pushes to GitHub
```

You can also pass a path: `python update_dashboard.py ~/Downloads/report.csv`.

### What the script does with the report

| Step | Same as the manual Excel process |
|---|---|
| Adds `units` = 1 for every order line | the units column |
| Keeps only lines where **all** of these are blank: cancellation reason id fk, cancellation reason, cancelled on, rto creation date, lost date, return creation date | filtering those columns to (Blanks) |
| Pivots on `created on` date → sum of `final amount` and units, by style ID | the pivot |
| Maps to the SKU plan on **Style ID** | the XLOOKUP |

Re-running with a newer report overwrites the dates it covers, so late cancellations
and returns are picked up automatically. Dates outside the report are left untouched.

## Start of each month (target + phasing)

1. Add a row to `inputs/targets/monthly_targets.csv`:

   ```
   month,target
   2026-12,5800000
   ```

2. Create `inputs/targets/2026-12.csv` with one row per day (copy `templates/target_template.csv`):

   ```
   date,day,event,offer_type,phasing
   2026-12-01,Tue,MFC,BAU,0.0330
   ```

   `phasing` is the traffic share for that day. DOD target = monthly target × phasing,
   and cumulative target is the running sum. If the phasing doesn't add up to exactly
   100%, it's rescaled so the days still sum to the monthly target (the script tells you).

3. Upload the SKU plan for **every NH SKU** you want tracked, as
   `inputs/sku_plans/2026-12.csv` (or `.xlsx`). Copy `templates/sku_plan_template.csv`:

   | NH SKU | Units | Final Amount | Category *(optional)* | Variant *(optional)* |
   |---|---|---|---|---|

   Units and Final Amount are the month's plan. Planned DRR = Units ÷ days in month,
   planned ₹/day = Final Amount ÷ days in month.

4. Upload the NH SKU ↔ Style ID mapping as `inputs/sku_mapping/2026-12.csv` (or `.xlsx`),
   one row per style ID (copy `templates/sku_mapping_template.csv`). An NH SKU with several
   style IDs gets the sales of all of them added together.

   If a month has no plan file, the latest earlier one is used. Mapping files **add up**:
   every file in `inputs/sku_mapping/` dated up to that month is applied (later files win),
   so a new file only needs new or changed rows. Column names are flexible
   (`NH SKU` / `nh_sku`, `Final Amount` / `Amount`, etc.).

5. Run `python update_dashboard.py --rebuild --push`.

The script tells you if any planned NH SKU has no style ID mapping (it'll show zero sales)
and if the SKU plan's total amount differs from the monthly target by more than 2%.
Every NH SKU in the plan appears on the dashboard, even with zero sales; style IDs that
sell but aren't mapped appear under "Not in plan".


## Mnow (Myntra Now) tab

Mnow orders are SJIT (po_type FBM) orders shipped from Myntra Now dark stores, so they are
already inside the Seller Orders Report: **they are not additional sales**. The tab counts them
from the report itself (order lines whose warehouse ID is `Type = Mnow` in `inputs/warehouses.csv`),
so total, SJIT and Mnow are on the same net basis and it updates with every daily run.

It shows Mnow orders by SKU and day, and Mnow as a % of each SKU's SJIT and total orders,
plus city and dark-store splits.

Optional: drop Myntra's Mnow sales file (`..._sale_raw_data.csv`) into `inputs/mnow_reports/`.
It adds Mnow GMV, a day-by-day check that every Mnow unit is in the orders report (same style,
same day, at a Mnow store; the file has no order IDs), and days the orders report hasn't reached yet.
A newer file replaces the dates it covers. If Myntra opens a new dark store, add it to
`inputs/warehouses.csv` with Type `Mnow`.

## What's where

```
update_dashboard.py           the script you run
dashboard_template.html       dashboard layout (data is injected into it)
inputs/
  sales_reports/              raw Myntra CSVs  (NOT committed – contains customer city/pincode)
  targets/                    monthly_targets.csv + YYYY-MM.csv phasing per month
  sku_plans/                  YYYY-MM.csv|xlsx  NH SKU, planned units, planned final amount
  sku_mapping/                YYYY-MM.csv|xlsx  NH SKU <-> Style ID
data/
  sales/YYYY-MM.csv           cleaned date × style units and revenue – one file per month, kept forever
  exports/                    YYYY-MM_dod_target_vs_actual.csv, YYYY-MM_sku_daily_units.csv / _revenue.csv
  meta.json, update_log.csv   data-through date per month, run history
docs/index.html               the dashboard (GitHub Pages serves this)
docs/downloads/               myntra_sku_daily_YYYY-MM.xlsx – the SKU daily sheet as Excel (Download Excel button)
excel_export.py               builds that Excel file
```

## Reading the dashboard

- **Target vs actual** – how far ahead/behind the cumulative target you are, the DRR needed
  for the rest of the month, a day strip (green = beat that day's target, red = missed),
  charts, and the full phasing table with day delta and cumulative delta.
  Delta = cumulative actual − cumulative target: negative means behind plan.
- **SKU daily** – units (or revenue) per NH SKU per day. Green = at or above planned DRR
  (or planned ₹/day in revenue view), red = below. Also shows month plan and % of month plan achieved. Search, filter by category, sort any column, or show only SKUs below plan MTD.
  SKUs selling but missing from the plan appear under "Not in plan".
  **Download Excel** gives the month as an .xlsx with two sheets (units, revenue), the same
  green/red colouring, filters on every column, and a totals row that follows the filter.
- **Categories** – the same grid rolled up by category.
- **SJIT share** – share of orders fulfilled from Myntra warehouses (`po_type` = FBM) vs our own
  (PPMP), overall and per NH SKU, day by day. Toggle net orders (after cancellations/returns) or
  all orders; show cells as share % or FBM/total; sort any column.
- **Unmapped styles** – style IDs that got orders this month but aren't in the NH SKU mapping
  (or map to an NH SKU missing from the plan), with orders, revenue and daily orders.
  Download as CSV, fill in the NH SKU column, paste into `inputs/sku_mapping/` and rerun.
- Use the month picker to look at any past month.

## Sharing via GitHub

```bash
git init && git add . && git commit -m "Myntra DOD dashboard"
git remote add origin https://github.com/<org>/myntra-dod-dashboard.git
git push -u origin main
```

Then in the repo: **Settings → Pages → Build from branch → `main` / `docs`**.

⚠️ A GitHub Pages site is publicly reachable by anyone with the link, even when the
repo is private (unless your org is on GitHub Enterprise Cloud with private Pages).
This dashboard shows revenue and targets, so if it shouldn't be public, keep the repo
private and have teammates open `docs/index.html` from a clone instead.
