# Prompt for Google AI Studio: KPI Dashboard Sample Repo

You are a coding agent. Generate the complete contents of a small public GitHub repository named `kpi-dashboard-sample` and push it to GitHub. Build exactly what is described below and nothing more.

## 1. Purpose

A runnable portfolio sample: Excel data sources, a Python/pandas pipeline, a static HTML daily KPI dashboard, and a GitHub Actions daily refresh. All data is synthetic and must be labelled "SAMPLE — synthetic data" everywhere.

## 2. Hard limits (do not cross)

- NO Tableau, NO Power BI. Use only Excel files, Python/pandas, and static HTML.
- NO real data: no real company or client names, no real figures. Use generic names only (for example "Sample Store").
- NO fabricated results: the README must not claim any real-world outcome, client result, rating, review, years of experience, or certification. Use only "sample / synthetic demo" language.
- NO secrets: no API keys, tokens, passwords, `.env` files, or credentials in code, config, or workflow files.
- NO paid services, database, backend server, or login/auth.
- Author for README and metadata: Baohui Liang (GitHub @BaohuiLiang). Add nothing else about the author.

## 3. Repository layout (create exactly this)

```
kpi-dashboard-sample/
├── README.md
├── requirements.txt          # pandas, openpyxl, pytest (pin major versions)
├── data/
│   ├── sales.xlsx
│   ├── operations.xlsx
│   ├── finance.xlsx
│   └── targets.xlsx
├── src/
│   ├── __init__.py
│   ├── generate_sample_data.py   # synthetic data generator (fixed seed)
│   └── build_dashboard.py        # pipeline entry point
├── tests/
│   └── test_pipeline.py
├── .github/workflows/
│   └── daily-refresh.yml
└── output/                       # generated and committed
    ├── kpi_summary.csv
    └── index.html
```

Do not overwrite or delete `SPEC.md` or `PROMPT_AI_STUDIO.md` if they exist in the repo. Do not add other frameworks, folders, or services. Python 3.11+. Only pandas and openpyxl for data work (plus pytest for tests).

## 4. KPI areas (at least 2 KPIs each)

1. Sales / Revenue: daily revenue, orders. Monthly targets for both.
2. Operations / Team: orders fulfilled, on-time rate (%), tickets resolved. Monthly targets for at least two of these.
3. Finance / Cost Control: daily cost, gross margin % = (revenue − cost) / revenue. Monthly targets for cost and margin %. Revenue for margin comes from the sales data.

## 5. Synthetic data (`data/`)

- `src/generate_sample_data.py` generates 90 consecutive days of daily data, one row per day per area, using a fixed seed (`SEED = 42`, `numpy.random.default_rng(SEED)` or `random.Random(SEED)`). Document the seed in the script and README. The output must be byte-for-byte reproducible in content.
- Date range: end the 90 days at a fixed date constant (for example 2026-12-07) so the data does not change between runs. Because LY comparison needs last-year values, also make the generator produce enough history for LY, LQ, and LM to be computable: either generate extra prior-period rows (for example 400 days total, with the last 90 days being the "current" window) or generate a clearly documented per-day `ly_value` column. Choose one approach and document it in the README. Keep the "90 days of daily data" requirement visible: the current window is 90 days.
- Files: `sales.xlsx`, `operations.xlsx`, `finance.xlsx` (one per area) and `targets.xlsx` (monthly targets, one row per month per KPI, covering all months in the data).
- Every Excel file must carry a visible label "SAMPLE — synthetic data": put it in a first-sheet header row or a dedicated `README` sheet, and in the sheet title. Files must open in Excel and LibreOffice.
- Include a small, deliberate number of data quality problems in the daily files so the cleaning step is meaningful: a few missing days, a few duplicate rows, and a few non-numeric cells (for example "n/a"). Keep them few and documented in the README.
- All values must be plausible but obviously fictional.

## 6. Pipeline (`src/build_dashboard.py`)

Run as `python -m src.build_dashboard`. Single entry point, readable, no framework. It must:

1. Read all four Excel files from `data/` with pandas/openpyxl (skip the label row/sheet correctly).
2. Clean and merge:
   - drop exact duplicate rows (keep the last per date),
   - coerce non-numeric cells to NaN and handle them (interpolate or fill, document which),
   - reindex to a full daily calendar so missing days are handled explicitly,
   - merge the three areas on date.
3. Compute for each KPI:
   - the daily value,
   - LY (same date last year), LQ (same date last quarter), LM (same date last month) comparison values, plus absolute and % change versus each,
   - variance versus target (absolute and %), where the monthly target is prorated to the day or compared at month-to-date level; document the rule,
   - variance versus prior period (absolute and %): versus the previous day and the previous month,
   - a simple projection: month-to-date run-rate extrapolated to month-end (no ML, no black box). Also show projected month-end versus monthly target. For rate KPIs (on-time %, margin %), project from month-to-date totals, not by summing rates.
4. Write a tidy summary to `output/kpi_summary.csv`, one row per KPI, with clear column names including `ly`, `lq`, `lm` (or `*_ly`, `*_lq`, `*_lm`) and variance columns such as `var_target_abs`, `var_target_pct`, `var_prior_abs`, `var_prior_pct`. Optionally also write `output/kpi_summary.json`.
5. Render `output/index.html`: a single static file, plain HTML/CSS, at most a small amount of vanilla JS, no framework, no CDN, no server needed, opens directly via `file://`. It must:
   - show all three KPI areas (Sales/Revenue, Operations/Team, Finance/Cost Control) in separate sections,
   - show per KPI: latest value, LY / LQ / LM comparisons, variance vs target and vs prior period (absolute and %), and the month-end projection,
   - use clear colour cues for favourable/unfavourable variance (note that for cost, lower is better),
   - include a visible banner "SAMPLE — synthetic data" at the top and a footer repeating it,
   - include the "as of" date and the generation timestamp,
   - include a simple trend visual per KPI using inline SVG or CSS (no external libraries).
   - be readable on a laptop and a phone (basic responsive CSS).

The pipeline must be deterministic given the data and "as of" date. The "as of" date defaults to the last date in the data and may be overridden by an optional CLI argument.

## 7. GitHub Actions (`.github/workflows/daily-refresh.yml`)

- Triggers: `schedule` (daily cron, for example `0 6 * * *`) and `workflow_dispatch` (manual).
- Permissions: `contents: write` only.
- Steps: checkout, set up Python 3.11, `pip install -r requirements.txt`, run `python -m pytest` FIRST, then run `python -m src.build_dashboard`, then commit and push the regenerated `output/` back to the repo only if it changed (use the built-in `GITHUB_TOKEN` via `actions/checkout`; no custom secrets).
- Chosen approach: commit regenerated `output/` back to the repo. Document this choice in the README.
- The file must be valid YAML.

## 8. Tests (`tests/test_pipeline.py`)

Pytest smoke tests that at least check:
- the pipeline runs end-to-end on the sample data without error,
- `output/index.html` is created and non-empty, and contains the text "SAMPLE",
- `output/kpi_summary.csv` exists and contains LY, LQ, LM columns and variance columns (vs target and vs prior period, absolute and %),
- all three areas appear in the summary,
- the synthetic data generator is reproducible with the fixed seed (two runs give identical content).

Tests should write to a temporary directory where practical so they do not corrupt committed output.

## 9. README.md (English, plain, no inflated claims)

Include:
- what this is, and that all data is synthetic and labelled SAMPLE,
- how to run locally: `pip install -r requirements.txt`, `python -m src.generate_sample_data` (optional regenerate), `python -m src.build_dashboard`, `python -m pytest`,
- how the daily refresh works (schedule + manual trigger, tests first, output committed back),
- the seed, the data quality problems included on purpose, and the LY/LQ/LM and projection rules,
- a short section "Mapping to the target job" listing how each part of the repo covers the requirements: three KPI areas, LY/LQ/LM comparisons, variance tracking, projections, Excel as source/backup, reliable refresh. Do not name the client, quote the budget, or claim any outcome,
- a "Deployment" note: the intended host is GitHub Pages serving static HTML from `output/`.

## 10. Deployment boundary

The deploy target is GitHub Pages (static HTML from `output/`). Your job is ONLY to create the repository content and push it. Do NOT enable GitHub Pages, do NOT change repository settings, branch protection, secrets, or Actions permissions, and do NOT create releases or other services. Enabling Pages is a later manual step by the repo owner.

## 11. Pre-push checklist (verify every item before pushing)

Run the project locally in your environment and confirm each item. Fix anything that fails. Do not push until all pass.

- [ ] `python -m pytest` passes, all tests green.
- [ ] Running `python -m src.build_dashboard` from a clean checkout regenerates `output/kpi_summary.csv` and `output/index.html`.
- [ ] `output/index.html` opens in a browser with no server, shows all three KPI areas, LY/LQ/LM comparisons, variance, and projections, and visibly says SAMPLE / synthetic data.
- [ ] The summary has LY, LQ, LM comparison columns and variance columns (vs target and vs prior period, absolute and %).
- [ ] The workflow is valid YAML, has a daily `schedule` and `workflow_dispatch`, and runs `pytest` before regenerating output.
- [ ] No secrets, keys, tokens, or passwords anywhere (`grep -ri "key\|token\|password"` over the repo finds nothing, except `GITHUB_TOKEN`-free workflow text; prefer nothing at all).
- [ ] README explains how to run, how refresh works, and how the repo maps to the job requirements, in plain English with no inflated claims.
- [ ] All four Excel files open in Excel/LibreOffice and contain only synthetic data with the SAMPLE label.
- [ ] No Tableau, Power BI, real data, fabricated results, database, backend, or auth anywhere.
- [ ] GitHub Pages and repo settings were not touched.

## Done criteria

- [ ] Pytest passes locally (all green).
- [ ] Clean-checkout run regenerates `output/kpi_summary.csv` and `output/index.html`; HTML works offline in a browser and shows 3 areas, LY/LQ/LM, variance, projections, and the SAMPLE label.
- [ ] Summary has LY, LQ, LM and variance columns (vs target and vs prior, absolute and %).
- [ ] Workflow is valid YAML, daily schedule + `workflow_dispatch`, pytest runs before regeneration.
- [ ] No secrets anywhere in the repo.
- [ ] README covers how to run, how refresh works, and the job mapping, with no inflated claims.
- [ ] Excel inputs open in Excel/LibreOffice and are synthetic only.
