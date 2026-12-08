# kpi-dashboard-sample

**SAMPLE — synthetic data.** A small, runnable portfolio sample showing an Excel-to-HTML daily KPI reporting pipeline built with Python, pandas, openpyxl, static HTML/CSS, and GitHub Actions.

All company names (`Sample Store`), figures, and targets in this repository are synthetic and exist solely for demonstration.

Author: Baohui Liang (GitHub @BaohuiLiang)

## What this repository contains

```text
kpi-dashboard-sample/
├── README.md
├── requirements.txt
├── data/
│   ├── sales.xlsx
│   ├── operations.xlsx
│   ├── finance.xlsx
│   └── targets.xlsx
├── src/
│   ├── __init__.py
│   ├── generate_sample_data.py
│   └── build_dashboard.py
├── tests/
│   └── test_pipeline.py
├── .github/workflows/
│   └── daily-refresh.yml
└── output/
    ├── kpi_summary.csv
    └── index.html
```

No BI platform (no Tableau, no Power BI), no database, no backend server, no authentication, and no secrets are used.

## KPI areas

1. **Sales / Revenue**
   - `daily_revenue` (USD, higher is better, monthly target)
   - `orders` (count, higher is better, monthly target)
2. **Operations / Team**
   - `orders_fulfilled` (count, higher is better, monthly target)
   - `on_time_rate_pct` (%, computed from `on_time_orders / orders_fulfilled`, higher is better, monthly target)
   - `tickets_resolved` (count, higher is better, monthly target)
3. **Finance / Cost Control**
   - `daily_cost` (USD, **lower is better**, monthly target)
   - `gross_margin_pct` (%, computed as `(daily_revenue - daily_cost) / daily_revenue`, higher is better, monthly target)

## Running locally

Requires Python 3.11 or newer.

```bash
pip install -r requirements.txt
python -m src.generate_sample_data
python -m src.build_dashboard
python -m pytest
```

After running `python -m src.build_dashboard`, open `output/index.html` directly in any browser (including via `file://` with no local server) and inspect `output/kpi_summary.csv`.

## Synthetic data design

- **Reproducible seed:** `SEED = 42` in `src/generate_sample_data.py`. Workbook metadata and ZIP timestamps are fixed so regenerating `data/*.xlsx` produces byte-for-byte identical files.
- **Active window and history:** The reporting end date is fixed at `2026-12-07`. The active reporting window is the latest **90 consecutive days** (`2026-09-09` through `2026-12-07`). To make Last Year (LY), Last Quarter (LQ), and Last Month (LM) comparisons directly computable from daily records without synthetic lookup columns, the generator produces **463 consecutive days** (`2025-09-01` through `2026-12-07`) and monthly targets for every month from `2025-09` through `2026-12`.
- **Visible labelling:** Every workbook carries `"SAMPLE — synthetic data"` in cell `A1` and in a `data_label` column.
- **Deliberate data quality problems:** To demonstrate defensive cleaning in `src/build_dashboard.py`, `src/generate_sample_data.py` injects 18 small defects inside the 90-day window (none on the `as_of` or LY/LQ/LM reference dates):
  - **Missing days (6 total):** `sales.xlsx` (`2026-10-14`, `2026-11-19`), `operations.xlsx` (`2026-10-03`, `2026-11-25`), `finance.xlsx` (`2026-10-22`, `2026-11-12`).
  - **Exact duplicate rows (6 total):** `sales.xlsx` (`2026-10-05`, `2026-11-02`), `operations.xlsx` (`2026-09-28`, `2026-11-15`), `finance.xlsx` (`2026-10-09`, `2026-11-28`).
  - **Non-numeric cells (6 total):** `sales.xlsx` (`"n/a"` on `2026-10-18`, `"TBD"` on `2026-11-09`), `operations.xlsx` (`"n/a"` on `2026-10-27`, `"--"` on `2026-11-21`), `finance.xlsx` (`"n/a"` on `2026-10-30`, `"pending"` on `2026-11-17`).

During cleaning, `src/build_dashboard.py` drops exact duplicate rows, coerces non-numeric values to `NaN`, reindexes every table to a continuous daily calendar, linearly interpolates isolated missing daily numeric cells, merges all three areas on `date`, and recomputes `on_time_rate_pct` and `gross_margin_pct` from cleaned base totals.

## Comparison, variance, and projection rules

- **LY, LQ, LM:** Value on the same calendar day 12 months (`2025-12-07`), 3 months (`2026-09-07`), and 1 month (`2026-11-07`) prior to the latest date (`2026-12-07`), alongside absolute and percentage change.
- **Variance vs prior period (`var_prior_abs`, `var_prior_pct`):** Latest day (`2026-12-07`) compared against the prior calendar day (`2026-12-06`).
- **Month-end projection (no ML):**
  - *Volume KPIs* (`daily_revenue`, `orders`, `orders_fulfilled`, `tickets_resolved`, `daily_cost`): `(month_to_date_total / days_elapsed) * days_in_month`.
  - *Rate KPIs* (`on_time_rate_pct`, `gross_margin_pct`): computed from month-to-date numerator and denominator totals (`on_time_orders / orders_fulfilled` and `(daily_revenue - daily_cost) / daily_revenue`), never by summing daily percentages.
- **Variance vs target (`var_target_abs`, `var_target_pct`):** Projected month-end value compared against the current month's target from `data/targets.xlsx`. For `daily_cost`, lower values than target are marked favorable.

## Automated daily refresh

`.github/workflows/daily-refresh.yml` runs daily at `06:00 UTC` (`cron: "0 6 * * *"`) and supports manual runs via `workflow_dispatch`. It uses only `permissions: contents: write` and the built-in `GITHUB_TOKEN`:

1. Checks out the repository and sets up Python 3.11.
2. Installs dependencies from `requirements.txt`.
3. Runs `python -m pytest` first so broken changes do not overwrite published outputs.
4. Runs `python -m src.build_dashboard` to regenerate `output/kpi_summary.csv` and `output/index.html`.
5. Commits and pushes changes under `output/` only when files actually differ.

## Mapping to the target job

This sample was built as a portfolio proof for Freelancer job 40853006, "Comprehensive Daily KPI Dashboard". It illustrates a lightweight daily KPI reporting workflow for small or mid-sized operations that maintain spreadsheets across departments:

- **Multi-sheet Excel ingestion:** Consolidates separate sales, operations, finance, and monthly target workbooks without manual copy-paste.
- **Resilient cleaning:** Automatically absorbs routine spreadsheet defects (duplicate exports, placeholder text like `"n/a"`, and skipped dates) while reporting cleaning counts directly on the dashboard.
- **Decision-ready comparisons:** Places latest daily values next to LY/LQ/LM history, prior-day movement, monthly target variance (with cost polarity handled correctly), and simple run-rate projections.
- **Zero-infrastructure delivery:** Produces a portable CSV summary and a single static HTML file that stakeholders can open on a laptop or phone, refreshed on a daily schedule via GitHub Actions.

## Deployment

The intended host is **GitHub Pages**, configured by the repository owner to serve static files from `output/` (or from a branch/folder publishing `output/index.html`). No server, database, or paid service is required.
