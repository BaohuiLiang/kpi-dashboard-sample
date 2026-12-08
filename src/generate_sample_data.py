"""Generate reproducible synthetic Excel datasets for the KPI dashboard sample.

All generated figures are fictional ("SAMPLE — synthetic data") for Sample Store.
Fixed seed: SEED = 42.
Fixed reporting end date: END_DATE = 2026-12-07.

Window design:
- Active reporting window: 90 consecutive calendar days (2026-09-09 to 2026-12-07).
- Full generated history: 463 consecutive calendar days (2025-09-01 to 2026-12-07)
  so that Last Year (LY), Last Quarter (LQ), and Last Month (LM) comparisons can be
  computed directly from prior-period daily rows without synthetic lookup columns.

Author: Baohui Liang (GitHub @BaohuiLiang)
"""

from __future__ import annotations

import argparse
import io
import math
import random
import re
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd

SEED = 42
END_DATE = date(2026, 12, 7)
REPORTING_WINDOW_DAYS = 90
HISTORY_START_DATE = date(2025, 9, 1)
SAMPLE_LABEL = "SAMPLE — synthetic data"
SAMPLE_ENTITY = "Sample Store"
FIXED_META_DATETIME = datetime(2026, 12, 7, 0, 0, 0)
FIXED_ZIP_DATE_TIME = (2026, 12, 7, 0, 0, 0)

# Deliberate, documented data quality defects injected inside the 90-day window.
# Chosen outside the as-of date (2026-12-07) and exact LY/LQ/LM reference dates.
MISSING_DAYS = {
    "sales": {date(2026, 10, 14), date(2026, 11, 19)},
    "operations": {date(2026, 10, 3), date(2026, 11, 25)},
    "finance": {date(2026, 10, 22), date(2026, 11, 12)},
}

DUPLICATE_DAYS = {
    "sales": [date(2026, 10, 5), date(2026, 11, 2)],
    "operations": [date(2026, 9, 28), date(2026, 11, 15)],
    "finance": [date(2026, 10, 9), date(2026, 11, 28)],
}

NON_NUMERIC_CELLS = {
    "sales": [
        (date(2026, 10, 18), "daily_revenue", "n/a"),
        (date(2026, 11, 9), "orders", "TBD"),
    ],
    "operations": [
        (date(2026, 10, 27), "tickets_resolved", "n/a"),
        (date(2026, 11, 21), "on_time_orders", "--"),
    ],
    "finance": [
        (date(2026, 10, 30), "daily_cost", "n/a"),
        (date(2026, 11, 17), "daily_cost", "pending"),
    ],
}


def _all_dates(start: date, end: date) -> list[date]:
    total = (end - start).days + 1
    return [start + timedelta(days=offset) for offset in range(total)]


def _seasonality_factor(day: date) -> float:
    """Deterministic annual + day-of-week pattern for plausible retail volumes."""
    day_of_year = day.timetuple().tm_yday
    annual_wave = 1.0 + 0.10 * math.sin(2.0 * math.pi * (day_of_year - 35) / 365.0)
    # Mild Q4 seasonal lift in November/December
    q4_lift = 1.08 if day.month in (11, 12) else 1.0
    # Weekday pattern (Mon=0 ... Sun=6): higher Thu-Sat, quieter Sun-Mon
    dow_weights = [0.91, 0.96, 1.00, 1.04, 1.11, 1.08, 0.90]
    return annual_wave * q4_lift * dow_weights[day.weekday()]


def _growth_factor(day: date) -> float:
    """Modest upward synthetic baseline drift across the 16-month history."""
    days_since_start = (day - HISTORY_START_DATE).days
    return 1.0 + 0.06 * (days_since_start / 365.0)


def _generate_clean_frames(seed: int = SEED) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    rng = random.Random(seed)
    dates = _all_dates(HISTORY_START_DATE, END_DATE)

    sales_rows: list[dict[str, object]] = []
    ops_rows: list[dict[str, object]] = []
    finance_rows: list[dict[str, object]] = []

    for day in dates:
        seasonal = _seasonality_factor(day)
        growth = _growth_factor(day)

        # Sales / Revenue
        base_orders = 215.0 * seasonal * growth
        orders = max(90, int(round(base_orders + rng.gauss(0.0, 11.0))))
        avg_order_value = 64.50 * (1.0 + 0.02 * math.cos(day.timetuple().tm_yday / 45.0)) + rng.gauss(0.0, 2.4)
        daily_revenue = round(orders * max(45.0, avg_order_value), 2)

        # Operations / Team
        fulfillment_ratio = min(1.03, max(0.93, 0.985 + rng.gauss(0.0, 0.014)))
        orders_fulfilled = max(80, int(round(orders * fulfillment_ratio)))
        on_time_prob = min(0.985, max(0.86, 0.942 + 0.012 * growth - 0.012 + rng.gauss(0.0, 0.013)))
        on_time_orders = min(orders_fulfilled, max(0, int(round(orders_fulfilled * on_time_prob))))
        on_time_rate_pct = round((on_time_orders / orders_fulfilled) * 100.0, 2)
        tickets_resolved = max(20, int(round(orders * 0.24 + rng.gauss(0.0, 5.5))))

        # Finance / Cost Control
        fixed_daily_overhead = 2850.0 * (1.0 + 0.03 * ((day - HISTORY_START_DATE).days / 365.0))
        variable_cost_rate = min(0.49, max(0.36, 0.415 + rng.gauss(0.0, 0.014)))
        daily_cost = round(fixed_daily_overhead + daily_revenue * variable_cost_rate, 2)

        day_str = day.isoformat()
        sales_rows.append(
            {
                "date": day_str,
                "entity": SAMPLE_ENTITY,
                "daily_revenue": daily_revenue,
                "orders": orders,
                "data_label": SAMPLE_LABEL,
            }
        )
        ops_rows.append(
            {
                "date": day_str,
                "entity": SAMPLE_ENTITY,
                "orders_fulfilled": orders_fulfilled,
                "on_time_orders": on_time_orders,
                "on_time_rate_pct": on_time_rate_pct,
                "tickets_resolved": tickets_resolved,
                "data_label": SAMPLE_LABEL,
            }
        )
        finance_rows.append(
            {
                "date": day_str,
                "entity": SAMPLE_ENTITY,
                "daily_cost": daily_cost,
                "data_label": SAMPLE_LABEL,
            }
        )

    sales_df = pd.DataFrame(sales_rows)
    ops_df = pd.DataFrame(ops_rows)
    finance_df = pd.DataFrame(finance_rows)

    # Monthly targets covering every calendar month present in the data
    months = sorted({d.strftime("%Y-%m") for d in dates})
    target_rows: list[dict[str, object]] = []
    for ym in months:
        year, month = map(int, ym.split("-"))
        next_month = date(year + 1, 1, 1) if month == 12 else date(year, month + 1, 1)
        days_in_month = (next_month - date(year, month, 1)).days
        mid_day = date(year, month, 15)
        scale = _seasonality_factor(mid_day) * _growth_factor(mid_day)

        # Realistic monthly target figures slightly above/around synthetic trend
        rev_target = round(days_in_month * 14150.0 * scale / 100.0) * 100.0
        orders_target = int(round(days_in_month * 218.0 * scale / 10.0) * 10)
        fulfilled_target = int(round(orders_target * 0.985))
        tickets_target = int(round(orders_target * 0.24))
        cost_target = round(days_in_month * (2850.0 + 14150.0 * scale * 0.41) / 100.0) * 100.0

        month_targets = [
            ("Sales / Revenue", "daily_revenue", "USD", rev_target),
            ("Sales / Revenue", "orders", "count", orders_target),
            ("Operations / Team", "orders_fulfilled", "count", fulfilled_target),
            ("Operations / Team", "on_time_rate_pct", "percent", 94.0),
            ("Operations / Team", "tickets_resolved", "count", tickets_target),
            ("Finance / Cost Control", "daily_cost", "USD", cost_target),
            ("Finance / Cost Control", "gross_margin_pct", "percent", 39.0),
        ]
        for area, kpi_key, unit, target_val in month_targets:
            target_rows.append(
                {
                    "month": ym,
                    "area": area,
                    "kpi_key": kpi_key,
                    "unit": unit,
                    "monthly_target": target_val,
                    "data_label": SAMPLE_LABEL,
                }
            )

    targets_df = pd.DataFrame(target_rows)
    return sales_df, ops_df, finance_df, targets_df


def _inject_quality_issues(
    df: pd.DataFrame,
    area_key: str,
) -> pd.DataFrame:
    """Inject a small, documented set of missing days, duplicates, and non-numeric cells."""
    out = df.copy()
    # 1. Remove missing days
    missing_strs = {d.isoformat() for d in MISSING_DAYS[area_key]}
    out = out[~out["date"].isin(missing_strs)].copy()

    # 2. Replace specific cells with non-numeric strings
    for col in out.columns:
        if any(c == col for _, c, _ in NON_NUMERIC_CELLS[area_key]):
            out[col] = out[col].astype(object)
    for bad_date, col_name, bad_value in NON_NUMERIC_CELLS[area_key]:
        mask = out["date"] == bad_date.isoformat()
        out.loc[mask, col_name] = bad_value

    # 3. Append exact duplicate rows
    dup_strs = [d.isoformat() for d in DUPLICATE_DAYS[area_key]]
    dup_rows = out[out["date"].isin(dup_strs)].copy()
    out = pd.concat([out, dup_rows], ignore_index=True)

    # Keep chronological ordering with duplicates adjacent to their original date
    out = out.sort_values(by=["date"], kind="mergesort").reset_index(drop=True)
    return out


def _write_deterministic_xlsx(
    df: pd.DataFrame,
    output_path: Path,
    sheet_title: str,
    banner_detail: str,
) -> None:
    """Write a styled Excel workbook with fixed metadata and ZIP timestamps for byte reproducibility."""
    wb = openpyxl.Workbook()
    wb.properties.creator = "Baohui Liang (@BaohuiLiang)"
    wb.properties.lastModifiedBy = "Baohui Liang (@BaohuiLiang)"
    wb.properties.title = f"{sheet_title} — {SAMPLE_LABEL}"
    wb.properties.created = FIXED_META_DATETIME
    wb.properties.modified = FIXED_META_DATETIME

    ws = wb.active
    ws.title = sheet_title

    # Row 1: Prominent SAMPLE banner
    banner_text = f"{SAMPLE_LABEL} | {SAMPLE_ENTITY} | {banner_detail}"
    ws.cell(row=1, column=1, value=banner_text)
    banner_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    banner_font = Font(name="Calibri", size=11, bold=True, color="92400E")
    for col_idx in range(1, len(df.columns) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.fill = banner_fill
        c.font = banner_font

    # Row 2: Explanatory subtitle
    ws.cell(
        row=2,
        column=1,
        value=(
            f"Synthetic portfolio demo generated with SEED={SEED}. "
            f"Active reporting window: 90 days ending {END_DATE.isoformat()}."
        ),
    )
    ws.cell(row=2, column=1).font = Font(name="Calibri", size=9, italic=True, color="475569")

    # Row 3: Column headers
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=3, column=col_idx, value=str(col_name))
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left")

    # Row 4+: Data rows
    for row_idx, row in enumerate(df.itertuples(index=False), start=4):
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)

    # Set readable column widths
    for col_idx, col_name in enumerate(df.columns, start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        max_len = max(
            len(str(col_name)),
            max((len(str(v)) for v in df[col_name].head(50)), default=0),
        )
        ws.column_dimensions[col_letter].width = min(32, max(14, max_len + 4))

    ws.freeze_panes = "A4"

    # Save to memory buffer and rewrite ZIP archive with deterministic timestamps & core.xml
    raw_buffer = io.BytesIO()
    wb.save(raw_buffer)
    raw_buffer.seek(0)

    fixed_iso = FIXED_META_DATETIME.strftime("%Y-%m-%dT%H:%M:%SZ")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(raw_buffer, "r") as zin:
        with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in sorted(zin.infolist(), key=lambda i: i.filename):
                data = zin.read(item.filename)
                if item.filename == "docProps/core.xml":
                    text = data.decode("utf-8")
                    text = re.sub(
                        r"(<dcterms:(?:created|modified)[^>]*>)[^<]*(</dcterms:(?:created|modified)>)",
                        rf"\g<1>{fixed_iso}\g<2>",
                        text,
                    )
                    data = text.encode("utf-8")
                zinfo = zipfile.ZipInfo(filename=item.filename, date_time=FIXED_ZIP_DATE_TIME)
                zinfo.compress_type = zipfile.ZIP_DEFLATED
                zinfo.external_attr = 0o644 << 16
                zout.writestr(zinfo, data)


def generate_all(output_dir: Path | str = Path("data"), seed: int = SEED) -> dict[str, Path]:
    """Generate all four synthetic Excel workbooks in output_dir."""
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    sales_clean, ops_clean, finance_clean, targets_df = _generate_clean_frames(seed=seed)

    sales_df = _inject_quality_issues(sales_clean, "sales")
    ops_df = _inject_quality_issues(ops_clean, "operations")
    finance_df = _inject_quality_issues(finance_clean, "finance")

    paths = {
        "sales": out_dir / "sales.xlsx",
        "operations": out_dir / "operations.xlsx",
        "finance": out_dir / "finance.xlsx",
        "targets": out_dir / "targets.xlsx",
    }

    _write_deterministic_xlsx(
        sales_df,
        paths["sales"],
        sheet_title="Sales",
        banner_detail="Daily Revenue & Orders",
    )
    _write_deterministic_xlsx(
        ops_df,
        paths["operations"],
        sheet_title="Operations",
        banner_detail="Fulfillment, On-Time Rate & Tickets",
    )
    _write_deterministic_xlsx(
        finance_df,
        paths["finance"],
        sheet_title="Finance",
        banner_detail="Daily Cost Control",
    )
    _write_deterministic_xlsx(
        targets_df,
        paths["targets"],
        sheet_title="Targets",
        banner_detail="Monthly KPI Targets",
    )
    return paths


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate synthetic KPI Excel workbooks.")
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("data"),
        help="Destination folder for generated .xlsx files (default: data).",
    )
    parser.add_argument(
        "--seed",
        type=int,
        default=SEED,
        help=f"Random seed for deterministic output (default: {SEED}).",
    )
    args = parser.parse_args()
    paths = generate_all(output_dir=args.output_dir, seed=args.seed)
    print(f"Generated {len(paths)} synthetic Excel files in {args.output_dir} (SEED={args.seed}):")
    for name, path in paths.items():
        print(f"  - {name}: {path}")


if __name__ == "__main__":
    main()
