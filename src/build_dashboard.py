"""Build the daily KPI summary CSV and self-contained static HTML dashboard.

Usage:
    python -m src.build_dashboard

Reads the four synthetic Excel workbooks from data/, cleans deliberate data quality
issues, computes daily metrics, LY/LQ/LM comparisons, variances vs target and prior
period, and month-to-date run-rate projections, then writes:
    - output/kpi_summary.csv
    - output/index.html

Author: Baohui Liang (GitHub @BaohuiLiang)
"""

from __future__ import annotations

import argparse
import calendar
from dataclasses import dataclass
from datetime import date, datetime, timezone
from html import escape
from pathlib import Path
from typing import Any

import pandas as pd

SAMPLE_BANNER_TEXT = "SAMPLE — synthetic data"
SAMPLE_ENTITY = "Sample Store"
ACTIVE_WINDOW_DAYS = 90
HEADER_ROW_INDEX = 2  # Row 1 = SAMPLE banner, Row 2 = subtitle, Row 3 = headers


@dataclass(frozen=True)
class KpiSpec:
    area: str
    key: str
    label: str
    unit: str  # "USD" | "count" | "percent"
    kpi_type: str  # "sum" | "rate"
    higher_is_better: bool
    numerator_col: str | None = None
    denominator_col: str | None = None


KPI_SPECS: list[KpiSpec] = [
    KpiSpec("Sales / Revenue", "daily_revenue", "Daily Revenue", "USD", "sum", True),
    KpiSpec("Sales / Revenue", "orders", "Orders", "count", "sum", True),
    KpiSpec("Operations / Team", "orders_fulfilled", "Orders Fulfilled", "count", "sum", True),
    KpiSpec(
        "Operations / Team",
        "on_time_rate_pct",
        "On-Time Rate",
        "percent",
        "rate",
        True,
        numerator_col="on_time_orders",
        denominator_col="orders_fulfilled",
    ),
    KpiSpec("Operations / Team", "tickets_resolved", "Tickets Resolved", "count", "sum", True),
    KpiSpec("Finance / Cost Control", "daily_cost", "Daily Cost", "USD", "sum", False),
    KpiSpec(
        "Finance / Cost Control",
        "gross_margin_pct",
        "Gross Margin",
        "percent",
        "rate",
        True,
        numerator_col="gross_profit",
        denominator_col="daily_revenue",
    ),
]


def _subtract_months(day: date, months: int) -> date:
    """Return the calendar date `months` prior, clamping to month-end if needed."""
    total_months = day.year * 12 + (day.month - 1) - months
    year = total_months // 12
    month = (total_months % 12) + 1
    max_day = calendar.monthrange(year, month)[1]
    return date(year, month, min(day.day, max_day))


def _read_excel_table(path: Path) -> pd.DataFrame:
    return pd.read_excel(path, header=HEADER_ROW_INDEX, engine="openpyxl", keep_default_na=False)


def _clean_daily_table(
    df: pd.DataFrame,
    numeric_cols: list[str],
    source_name: str,
) -> tuple[pd.DataFrame, dict[str, int]]:
    """Clean one daily source table: deduplicate, coerce non-numeric, reindex full calendar."""
    stats: dict[str, int] = {
        "source": source_name,  # type: ignore[dict-item]
        "raw_rows": int(len(df)),
        "duplicates_dropped": 0,
        "non_numeric_coerced": 0,
        "missing_days_added": 0,
    }

    work = df.copy()
    before_dedup = len(work)
    work = work.drop_duplicates()
    stats["duplicates_dropped"] = int(before_dedup - len(work))

    work["date"] = pd.to_datetime(work["date"], errors="coerce")
    work = work.dropna(subset=["date"]).sort_values("date")
    # If any duplicate dates remain after exact dedup, keep the first record
    extra_date_dups = int(work.duplicated(subset=["date"]).sum())
    if extra_date_dups > 0:
        work = work.drop_duplicates(subset=["date"], keep="first")
        stats["duplicates_dropped"] += extra_date_dups

    for col in numeric_cols:
        original_non_null = work[col].notna()
        coerced = pd.to_numeric(work[col], errors="coerce")
        newly_null = int((original_non_null & coerced.isna()).sum())
        stats["non_numeric_coerced"] += newly_null
        work[col] = coerced

    full_index = pd.date_range(start=work["date"].min(), end=work["date"].max(), freq="D")
    work = work.set_index("date").reindex(full_index)
    work.index.name = "date"
    stats["missing_days_added"] = int(len(full_index) - (len(df) - stats["duplicates_dropped"]))

    # Fill isolated missing days and coerced NaNs linearly across adjacent calendar days
    for col in numeric_cols:
        work[col] = work[col].interpolate(method="linear").bfill().ffill()

    return work[numeric_cols].reset_index(), stats


def load_and_clean(data_dir: Path) -> tuple[pd.DataFrame, pd.DataFrame, list[dict[str, Any]]]:
    """Load, clean, and merge sales, operations, finance, and targets workbooks."""
    sales_raw = _read_excel_table(data_dir / "sales.xlsx")
    ops_raw = _read_excel_table(data_dir / "operations.xlsx")
    finance_raw = _read_excel_table(data_dir / "finance.xlsx")
    targets_raw = _read_excel_table(data_dir / "targets.xlsx")

    sales_clean, sales_stats = _clean_daily_table(
        sales_raw, ["daily_revenue", "orders"], "sales.xlsx"
    )
    ops_clean, ops_stats = _clean_daily_table(
        ops_raw,
        ["orders_fulfilled", "on_time_orders", "on_time_rate_pct", "tickets_resolved"],
        "operations.xlsx",
    )
    finance_clean, finance_stats = _clean_daily_table(
        finance_raw, ["daily_cost"], "finance.xlsx"
    )

    merged = (
        sales_clean.merge(ops_clean, on="date", how="outer")
        .merge(finance_clean, on="date", how="outer")
        .sort_values("date")
        .reset_index(drop=True)
    )

    # Reindex merged frame to guaranteed continuous daily calendar
    full_cal = pd.date_range(merged["date"].min(), merged["date"].max(), freq="D")
    merged = merged.set_index("date").reindex(full_cal)
    merged.index.name = "date"
    num_cols = [
        "daily_revenue",
        "orders",
        "orders_fulfilled",
        "on_time_orders",
        "tickets_resolved",
        "daily_cost",
    ]
    for col in num_cols:
        merged[col] = merged[col].interpolate(method="linear").bfill().ffill()

    # Recompute derived KPIs cleanly from base totals
    merged["gross_profit"] = merged["daily_revenue"] - merged["daily_cost"]
    merged["on_time_rate_pct"] = (merged["on_time_orders"] / merged["orders_fulfilled"]) * 100.0
    merged["gross_margin_pct"] = (merged["gross_profit"] / merged["daily_revenue"]) * 100.0
    merged = merged.reset_index()

    targets_clean = targets_raw.copy()
    targets_clean["monthly_target"] = pd.to_numeric(targets_clean["monthly_target"], errors="coerce")
    targets_clean = targets_clean.dropna(subset=["month", "kpi_key", "monthly_target"])

    return merged, targets_clean, [sales_stats, ops_stats, finance_stats]


def _safe_pct_change(current: float, baseline: float) -> float:
    if baseline == 0 or pd.isna(baseline):
        return 0.0
    return ((current - baseline) / abs(baseline)) * 100.0


def compute_kpi_summary(
    daily_df: pd.DataFrame,
    targets_df: pd.DataFrame,
) -> tuple[pd.DataFrame, date]:
    """Compute latest value, LY/LQ/LM, variances, and MTD run-rate projections per KPI."""
    indexed = daily_df.set_index("date").sort_index()
    as_of_ts = indexed.index.max()
    as_of_date = as_of_ts.date()

    prior_day_ts = pd.Timestamp(as_of_date) - pd.Timedelta(days=1)
    ly_ts = pd.Timestamp(_subtract_months(as_of_date, 12))
    lq_ts = pd.Timestamp(_subtract_months(as_of_date, 3))
    lm_ts = pd.Timestamp(_subtract_months(as_of_date, 1))

    month_key = as_of_date.strftime("%Y-%m")
    days_in_month = calendar.monthrange(as_of_date.year, as_of_date.month)[1]
    days_elapsed = as_of_date.day
    month_start_ts = pd.Timestamp(date(as_of_date.year, as_of_date.month, 1))
    mtd_df = indexed.loc[month_start_ts:as_of_ts]

    target_lookup = (
        targets_df[targets_df["month"] == month_key]
        .set_index("kpi_key")["monthly_target"]
        .to_dict()
    )

    rows: list[dict[str, Any]] = []
    for spec in KPI_SPECS:
        latest_val = float(indexed.loc[as_of_ts, spec.key])
        prior_val = float(indexed.loc[prior_day_ts, spec.key])
        ly_val = float(indexed.loc[ly_ts, spec.key])
        lq_val = float(indexed.loc[lq_ts, spec.key])
        lm_val = float(indexed.loc[lm_ts, spec.key])

        monthly_target = float(target_lookup[spec.key])

        if spec.kpi_type == "sum":
            mtd_value = float(mtd_df[spec.key].sum())
            projected_month_end = (mtd_value / days_elapsed) * days_in_month
            daily_target_ref = monthly_target / days_in_month
        else:
            # Rate KPIs: project from month-to-date totals, never by summing daily rates
            assert spec.numerator_col is not None and spec.denominator_col is not None
            mtd_num = float(mtd_df[spec.numerator_col].sum())
            mtd_den = float(mtd_df[spec.denominator_col].sum())
            mtd_value = (mtd_num / mtd_den) * 100.0 if mtd_den else 0.0
            proj_num = (mtd_num / days_elapsed) * days_in_month
            proj_den = (mtd_den / days_elapsed) * days_in_month
            projected_month_end = (proj_num / proj_den) * 100.0 if proj_den else 0.0
            daily_target_ref = monthly_target

        var_prior_abs = latest_val - prior_val
        var_prior_pct = _safe_pct_change(latest_val, prior_val)

        ly_abs = latest_val - ly_val
        ly_pct = _safe_pct_change(latest_val, ly_val)
        lq_abs = latest_val - lq_val
        lq_pct = _safe_pct_change(latest_val, lq_val)
        lm_abs = latest_val - lm_val
        lm_pct = _safe_pct_change(latest_val, lm_val)

        var_target_abs = projected_month_end - monthly_target
        var_target_pct = _safe_pct_change(projected_month_end, monthly_target)

        favorable_vs_target = (
            var_target_abs >= 0 if spec.higher_is_better else var_target_abs <= 0
        )
        near_target = abs(var_target_pct) <= 2.0
        if favorable_vs_target:
            status = "On Track"
        elif near_target:
            status = "Watch"
        else:
            status = "Off Target"

        rows.append(
            {
                "area": spec.area,
                "kpi_key": spec.key,
                "kpi_label": spec.label,
                "unit": spec.unit,
                "kpi_type": spec.kpi_type,
                "higher_is_better": spec.higher_is_better,
                "as_of_date": as_of_date.isoformat(),
                "days_elapsed": days_elapsed,
                "days_in_month": days_in_month,
                "latest_value": round(latest_val, 2),
                "prior_day": round(prior_val, 2),
                "var_prior_abs": round(var_prior_abs, 2),
                "var_prior_pct": round(var_prior_pct, 2),
                "ly": round(ly_val, 2),
                "ly_abs_change": round(ly_abs, 2),
                "ly_pct_change": round(ly_pct, 2),
                "lq": round(lq_val, 2),
                "lq_abs_change": round(lq_abs, 2),
                "lq_pct_change": round(lq_pct, 2),
                "lm": round(lm_val, 2),
                "lm_abs_change": round(lm_abs, 2),
                "lm_pct_change": round(lm_pct, 2),
                "mtd_value": round(mtd_value, 2),
                "projected_month_end": round(projected_month_end, 2),
                "monthly_target": round(monthly_target, 2),
                "daily_target_ref": round(daily_target_ref, 2),
                "var_target_abs": round(var_target_abs, 2),
                "var_target_pct": round(var_target_pct, 2),
                "status": status,
            }
        )

    return pd.DataFrame(rows), as_of_date


def _fmt_value(val: float, unit: str) -> str:
    if unit == "USD":
        return f"${val:,.0f}" if abs(val) >= 1000 else f"${val:,.2f}"
    if unit == "percent":
        return f"{val:.1f}%"
    return f"{val:,.0f}"


def _fmt_delta(val: float, unit: str) -> str:
    sign = "+" if val > 0 else ("-" if val < 0 else "")
    abs_val = abs(val)
    if unit == "USD":
        return f"{sign}${abs_val:,.0f}" if abs_val >= 1000 else f"{sign}${abs_val:,.2f}"
    if unit == "percent":
        return f"{sign}{abs_val:.1f} pp"
    return f"{sign}{abs_val:,.0f}"


def _fmt_pct(pct: float) -> str:
    sign = "+" if pct > 0 else ("-" if pct < 0 else "")
    return f"{sign}{abs(pct):.1f}%"


def _tone_class(delta: float, higher_is_better: bool) -> str:
    if abs(delta) < 1e-9:
        return "tone-neutral"
    is_good = delta > 0 if higher_is_better else delta < 0
    return "tone-good" if is_good else "tone-bad"


def _direction_arrow(delta: float) -> str:
    if delta > 0:
        return "&#9650;"
    if delta < 0:
        return "&#9660;"
    return "&#9644;"


def _build_sparkline_svg(
    values: list[float],
    target_ref: float,
    higher_is_better: bool,
    unit: str,
    label: str,
) -> str:
    """Build a crisp inline SVG sparkline with target reference line and end marker."""
    width = 320
    height = 76
    pad_x = 6
    pad_y = 10

    min_v = min(min(values), target_ref)
    max_v = max(max(values), target_ref)
    span = max_v - min_v if max_v > min_v else 1.0
    # Add 8% vertical breathing room
    lo = min_v - span * 0.08
    hi = max_v + span * 0.08
    denom = hi - lo

    n = len(values)
    step_x = (width - 2 * pad_x) / max(1, n - 1)

    def y_coord(v: float) -> float:
        return pad_y + (1.0 - (v - lo) / denom) * (height - 2 * pad_y)

    points = [f"{pad_x + i * step_x:.1f},{y_coord(v):.1f}" for i, v in enumerate(values)]
    polyline_pts = " ".join(points)

    first_x = f"{pad_x:.1f}"
    last_x = f"{pad_x + (n - 1) * step_x:.1f}"
    bottom_y = f"{height - pad_y:.1f}"
    area_pts = f"{first_x},{bottom_y} {polyline_pts} {last_x},{bottom_y}"

    target_y = y_coord(target_ref)
    latest_v = values[-1]
    latest_y = y_coord(latest_v)

    is_good_latest = (latest_v >= target_ref) if higher_is_better else (latest_v <= target_ref)
    stroke_color = "#15803d" if is_good_latest else "#b91c1c"
    fill_color = "rgba(21, 128, 61, 0.10)" if is_good_latest else "rgba(185, 28, 28, 0.09)"

    aria = escape(
        f"{label} 90-day trend. Min {_fmt_value(min(values), unit)}, "
        f"Max {_fmt_value(max(values), unit)}, Latest {_fmt_value(latest_v, unit)}."
    )

    return f"""
    <svg class="sparkline" viewBox="0 0 {width} {height}" role="img" aria-label="{aria}" preserveAspectRatio="none">
      <line x1="{pad_x}" y1="{target_y:.1f}" x2="{width - pad_x}" y2="{target_y:.1f}"
            stroke="#94a3b8" stroke-width="1" stroke-dasharray="3 3" />
      <polygon points="{area_pts}" fill="{fill_color}" />
      <polyline points="{polyline_pts}" fill="none" stroke="{stroke_color}" stroke-width="1.8"
                stroke-linejoin="round" stroke-linecap="round" />
      <circle cx="{last_x}" cy="{latest_y:.1f}" r="3.2" fill="{stroke_color}" stroke="#ffffff" stroke-width="1.2" />
    </svg>
    """.strip()


def render_html(
    summary_df: pd.DataFrame,
    daily_df: pd.DataFrame,
    cleaning_stats: list[dict[str, Any]],
    as_of_date: date,
    generated_at_utc: str,
) -> str:
    """Render a single self-contained static HTML dashboard file."""
    window_df = daily_df.sort_values("date").tail(ACTIVE_WINDOW_DAYS).reset_index(drop=True)
    window_start = window_df["date"].min().date().isoformat()
    window_end = window_df["date"].max().date().isoformat()

    areas = ["Sales / Revenue", "Operations / Team", "Finance / Cost Control"]
    area_slugs = {
        "Sales / Revenue": "sales",
        "Operations / Team": "operations",
        "Finance / Cost Control": "finance",
    }

    on_track_count = int((summary_df["status"] == "On Track").sum())
    watch_count = int((summary_df["status"] == "Watch").sum())
    off_target_count = int((summary_df["status"] == "Off Target").sum())

    # Build area sections
    area_sections_html: list[str] = []
    for area in areas:
        area_rows = summary_df[summary_df["area"] == area]
        cards_html: list[str] = []
        for _, row in area_rows.iterrows():
            unit = str(row["unit"])
            hib = bool(row["higher_is_better"])
            key = str(row["kpi_key"])
            label = str(row["kpi_label"])
            series_90 = [float(v) for v in window_df[key].tolist()]
            series_30 = series_90[-30:]

            svg_90 = _build_sparkline_svg(series_90, float(row["daily_target_ref"]), hib, unit, label)
            svg_30 = _build_sparkline_svg(series_30, float(row["daily_target_ref"]), hib, unit, label)

            prior_tone = _tone_class(float(row["var_prior_abs"]), hib)
            target_tone = _tone_class(float(row["var_target_abs"]), hib)
            ly_tone = _tone_class(float(row["ly_abs_change"]), hib)
            lq_tone = _tone_class(float(row["lq_abs_change"]), hib)
            lm_tone = _tone_class(float(row["lm_abs_change"]), hib)

            status_str = str(row["status"])
            status_cls = (
                "status-good"
                if status_str == "On Track"
                else ("status-watch" if status_str == "Watch" else "status-bad")
            )
            polarity_note = "Lower is better" if not hib else "Higher is better"
            mtd_label = (
                f"MTD { _fmt_value(float(row['mtd_value']), unit) } "
                f"({int(row['days_elapsed'])}/{int(row['days_in_month'])}d)"
            )
            daily_ref_label = (
                f"Target ref: {_fmt_value(float(row['daily_target_ref']), unit)}/day"
                if row["kpi_type"] == "sum"
                else f"Target ref: {_fmt_value(float(row['daily_target_ref']), unit)}"
            )

            cards_html.append(
                f"""
                <article class="kpi-card">
                  <div class="kpi-head">
                    <div>
                      <h3 class="kpi-title">{escape(label)}</h3>
                      <p class="kpi-meta">{escape(polarity_note)} &middot; {escape(mtd_label)}</p>
                    </div>
                    <span class="status-text {status_cls}">{escape(status_str)}</span>
                  </div>

                  <div class="kpi-primary-row">
                    <div class="kpi-latest">
                      <span class="field-label">Latest ({as_of_date.isoformat()})</span>
                      <span class="big-num">{escape(_fmt_value(float(row["latest_value"]), unit))}</span>
                    </div>
                    <div class="kpi-prior">
                      <span class="field-label">vs Prior Day</span>
                      <span class="delta-num {prior_tone}">
                        {_direction_arrow(float(row["var_prior_abs"]))}
                        {escape(_fmt_delta(float(row["var_prior_abs"]), unit))}
                        ({escape(_fmt_pct(float(row["var_prior_pct"])))})
                      </span>
                    </div>
                  </div>

                  <div class="spark-block">
                    <div class="spark-caption">
                      <span class="spark-window-label">90-day daily trend</span>
                      <span>{escape(daily_ref_label)}</span>
                    </div>
                    <div class="spark-svg spark-90">{svg_90}</div>
                    <div class="spark-svg spark-30" hidden>{svg_30}</div>
                    <div class="spark-bounds">
                      <span>Min: {escape(_fmt_value(min(series_90), unit))}</span>
                      <span>Max: {escape(_fmt_value(max(series_90), unit))}</span>
                    </div>
                  </div>

                  <div class="projection-row">
                    <div>
                      <span class="field-label">Month-End Projection</span>
                      <span class="med-num">{escape(_fmt_value(float(row["projected_month_end"]), unit))}</span>
                    </div>
                    <div>
                      <span class="field-label">Monthly Target</span>
                      <span class="med-num">{escape(_fmt_value(float(row["monthly_target"]), unit))}</span>
                    </div>
                    <div class="align-right">
                      <span class="field-label">Var vs Target</span>
                      <span class="delta-num {target_tone}">
                        {_direction_arrow(float(row["var_target_abs"]))}
                        {escape(_fmt_delta(float(row["var_target_abs"]), unit))}
                        ({escape(_fmt_pct(float(row["var_target_pct"])))})
                      </span>
                    </div>
                  </div>

                  <dl class="period-grid">
                    <div class="period-cell">
                      <dt>LY (Last Year)</dt>
                      <dd class="period-base">{escape(_fmt_value(float(row["ly"]), unit))}</dd>
                      <dd class="period-delta {ly_tone}">
                        {escape(_fmt_delta(float(row["ly_abs_change"]), unit))} ({escape(_fmt_pct(float(row["ly_pct_change"])))})
                      </dd>
                    </div>
                    <div class="period-cell">
                      <dt>LQ (Last Quarter)</dt>
                      <dd class="period-base">{escape(_fmt_value(float(row["lq"]), unit))}</dd>
                      <dd class="period-delta {lq_tone}">
                        {escape(_fmt_delta(float(row["lq_abs_change"]), unit))} ({escape(_fmt_pct(float(row["lq_pct_change"])))})
                      </dd>
                    </div>
                    <div class="period-cell">
                      <dt>LM (Last Month)</dt>
                      <dd class="period-base">{escape(_fmt_value(float(row["lm"]), unit))}</dd>
                      <dd class="period-delta {lm_tone}">
                        {escape(_fmt_delta(float(row["lm_abs_change"]), unit))} ({escape(_fmt_pct(float(row["lm_pct_change"])))})
                      </dd>
                    </div>
                  </dl>
                </article>
                """
            )

        area_sections_html.append(
            f"""
            <section class="area-section" data-area="{area_slugs[area]}">
              <div class="section-head">
                <h2>{escape(area)}</h2>
                <span class="section-sub">{len(area_rows)} KPIs tracked</span>
              </div>
              <div class="card-grid">
                {''.join(cards_html)}
              </div>
            </section>
            """
        )

    # Build summary table rows
    table_rows_html: list[str] = []
    for _, row in summary_df.iterrows():
        unit = str(row["unit"])
        hib = bool(row["higher_is_better"])
        t_tone = _tone_class(float(row["var_target_abs"]), hib)
        p_tone = _tone_class(float(row["var_prior_abs"]), hib)
        table_rows_html.append(
            f"""
            <tr>
              <td>{escape(str(row["area"]))}</td>
              <td class="strong-cell">{escape(str(row["kpi_label"]))}{"" if hib else " <span class='lower-note'>(lower better)</span>"}</td>
              <td class="num">{escape(_fmt_value(float(row["latest_value"]), unit))}</td>
              <td class="num {p_tone}">{escape(_fmt_pct(float(row["var_prior_pct"])))}</td>
              <td class="num">{escape(_fmt_value(float(row["ly"]), unit))} <span class="muted">({escape(_fmt_pct(float(row["ly_pct_change"])))})</span></td>
              <td class="num">{escape(_fmt_value(float(row["lq"]), unit))} <span class="muted">({escape(_fmt_pct(float(row["lq_pct_change"])))})</span></td>
              <td class="num">{escape(_fmt_value(float(row["lm"]), unit))} <span class="muted">({escape(_fmt_pct(float(row["lm_pct_change"])))})</span></td>
              <td class="num">{escape(_fmt_value(float(row["projected_month_end"]), unit))}</td>
              <td class="num">{escape(_fmt_value(float(row["monthly_target"]), unit))}</td>
              <td class="num {t_tone}">{escape(_fmt_pct(float(row["var_target_pct"])))}</td>
            </tr>
            """
        )

    # Cleaning audit rows
    audit_rows_html: list[str] = []
    for item in cleaning_stats:
        audit_rows_html.append(
            f"""
            <tr>
              <td class="strong-cell">{escape(str(item["source"]))}</td>
              <td class="num">{int(item["raw_rows"])}</td>
              <td class="num">{int(item["duplicates_dropped"])}</td>
              <td class="num">{int(item["non_numeric_coerced"])}</td>
              <td class="num">{int(item["missing_days_added"])}</td>
            </tr>
            """
        )

    return f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Daily KPI Dashboard — {SAMPLE_ENTITY} ({SAMPLE_BANNER_TEXT})</title>
  <style>
    :root {{
      --bg: #f8fafc;
      --surface: #ffffff;
      --surface-subtle: #f1f5f9;
      --border: #e2e8f0;
      --border-strong: #cbd5e1;
      --ink: #0f172a;
      --ink-secondary: #475569;
      --ink-muted: #64748b;
      --banner-bg: #fef3c7;
      --banner-border: #f59e0b;
      --banner-ink: #78350f;
      --good: #15803d;
      --watch: #b45309;
      --bad: #b91c1c;
      --accent: #0f172a;
    }}

    * {{ box-sizing: border-box; }}

    body {{
      margin: 0;
      background: var(--bg);
      color: var(--ink);
      font-family: system-ui, -apple-system, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      font-size: 14px;
      line-height: 1.5;
      -webkit-font-smoothing: antialiased;
    }}

    .sample-banner {{
      background: var(--banner-bg);
      color: var(--banner-ink);
      border-bottom: 1px solid var(--banner-border);
      padding: 10px 20px;
      font-size: 13px;
      font-weight: 600;
      text-align: center;
      letter-spacing: 0.01em;
    }}

    .page {{
      max-width: 1200px;
      margin: 0 auto;
      padding: 28px 20px 48px;
    }}

    .report-header {{
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: flex-end;
      gap: 16px;
      padding-bottom: 20px;
      border-bottom: 1px solid var(--border);
      margin-bottom: 24px;
    }}

    .report-header h1 {{
      margin: 0 0 6px;
      font-size: clamp(1.5rem, 2.8vw, 2rem);
      font-weight: 700;
      letter-spacing: -0.02em;
      line-height: 1.2;
    }}

    .header-meta {{
      margin: 0;
      color: var(--ink-secondary);
      font-size: 13px;
    }}

    .controls-bar {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 24px;
    }}

    .segmented {{
      display: inline-flex;
      background: var(--surface-subtle);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 3px;
      gap: 2px;
    }}

    .segmented button {{
      appearance: none;
      border: 0;
      background: transparent;
      color: var(--ink-secondary);
      font: inherit;
      font-size: 13px;
      font-weight: 500;
      padding: 6px 12px;
      border-radius: 6px;
      cursor: pointer;
      white-space: nowrap;
      transition: background-color 150ms ease, color 150ms ease;
    }}

    .segmented button:hover {{
      color: var(--ink);
    }}

    .segmented button[aria-pressed="true"] {{
      background: var(--surface);
      color: var(--ink);
      box-shadow: 0 1px 2px rgba(15, 23, 42, 0.08);
    }}

    .summary-strip {{
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 12px;
      margin-bottom: 28px;
    }}

    .summary-item {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 14px 16px;
    }}

    .summary-item .field-label {{
      display: block;
      margin-bottom: 4px;
    }}

    .summary-item .summary-val {{
      font-size: 20px;
      font-weight: 700;
      font-variant-numeric: tabular-nums;
      letter-spacing: -0.01em;
    }}

    .area-section {{
      margin-bottom: 32px;
    }}

    .section-head {{
      display: flex;
      align-items: baseline;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 14px;
    }}

    .section-head h2 {{
      margin: 0;
      font-size: 18px;
      font-weight: 700;
      letter-spacing: -0.01em;
    }}

    .section-sub {{
      font-size: 13px;
      color: var(--ink-muted);
    }}

    .card-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(330px, 1fr));
      gap: 16px;
    }}

    .kpi-card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 18px;
      display: flex;
      flex-direction: column;
      gap: 14px;
    }}

    .kpi-head {{
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      gap: 12px;
    }}

    .kpi-title {{
      margin: 0;
      font-size: 15px;
      font-weight: 700;
      color: var(--ink);
    }}

    .kpi-meta {{
      margin: 2px 0 0;
      font-size: 12px;
      color: var(--ink-muted);
    }}

    .status-text {{
      font-size: 12px;
      font-weight: 600;
      white-space: nowrap;
    }}

    .status-good {{ color: var(--good); }}
    .status-watch {{ color: var(--watch); }}
    .status-bad {{ color: var(--bad); }}

    .kpi-primary-row {{
      display: flex;
      justify-content: space-between;
      align-items: baseline;
      gap: 12px;
    }}

    .field-label {{
      display: block;
      font-size: 12px;
      color: var(--ink-muted);
    }}

    .big-num {{
      font-size: 26px;
      font-weight: 700;
      letter-spacing: -0.02em;
      font-variant-numeric: tabular-nums;
      font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
    }}

    .med-num {{
      font-size: 14px;
      font-weight: 600;
      font-variant-numeric: tabular-nums;
      font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
    }}

    .kpi-prior {{
      text-align: right;
    }}

    .delta-num {{
      font-size: 13px;
      font-weight: 600;
      font-variant-numeric: tabular-nums;
      font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
      white-space: nowrap;
    }}

    .tone-good {{ color: var(--good); }}
    .tone-bad {{ color: var(--bad); }}
    .tone-neutral {{ color: var(--ink-secondary); }}

    .spark-block {{
      padding-top: 8px;
      border-top: 1px solid var(--border);
    }}

    .spark-caption,
    .spark-bounds {{
      display: flex;
      justify-content: space-between;
      font-size: 11px;
      color: var(--ink-muted);
      font-variant-numeric: tabular-nums;
    }}

    .spark-caption {{ margin-bottom: 4px; }}
    .spark-bounds {{ margin-top: 4px; }}

    .sparkline {{
      display: block;
      width: 100%;
      height: 76px;
    }}

    .projection-row {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 8px;
      padding-top: 12px;
      border-top: 1px solid var(--border);
    }}

    .align-right {{ text-align: right; }}

    .period-grid {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 10px;
      margin: 0;
      padding-top: 12px;
      border-top: 1px solid var(--border);
    }}

    .period-cell dt {{
      font-size: 11px;
      color: var(--ink-muted);
      margin-bottom: 2px;
    }}

    .period-cell dd {{
      margin: 0;
      font-variant-numeric: tabular-nums;
      font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
    }}

    .period-base {{
      font-size: 13px;
      font-weight: 600;
      color: var(--ink);
    }}

    .period-delta {{
      font-size: 11px;
      font-weight: 600;
    }}

    .table-wrap {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 10px;
      overflow-x: auto;
      margin-bottom: 28px;
    }}

    table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 13px;
    }}

    th, td {{
      padding: 10px 12px;
      border-bottom: 1px solid var(--border);
      text-align: left;
      white-space: nowrap;
    }}

    th {{
      background: var(--surface-subtle);
      color: var(--ink-secondary);
      font-weight: 600;
      font-size: 12px;
    }}

    tr:last-child td {{ border-bottom: 0; }}

    .num {{
      text-align: right;
      font-variant-numeric: tabular-nums;
      font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
    }}

    .strong-cell {{ font-weight: 600; }}
    .muted {{ color: var(--ink-muted); font-weight: 400; }}
    .lower-note {{ color: var(--ink-muted); font-size: 11px; font-weight: 400; }}

    .notes-grid {{
      display: grid;
      grid-template-columns: 1.2fr 1fr;
      gap: 20px;
      margin-bottom: 28px;
    }}

    .note-box {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 18px;
    }}

    .note-box h3 {{
      margin: 0 0 10px;
      font-size: 15px;
      font-weight: 700;
    }}

    .note-box ul {{
      margin: 0;
      padding-left: 18px;
      color: var(--ink-secondary);
      font-size: 13px;
    }}

    .note-box li {{ margin-bottom: 6px; }}

    .site-footer {{
      border-top: 1px solid var(--border);
      padding-top: 18px;
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      gap: 10px;
      font-size: 12px;
      color: var(--ink-muted);
    }}

    .footer-sample {{
      background: var(--banner-bg);
      color: var(--banner-ink);
      border-top: 1px solid var(--banner-border);
      padding: 12px 20px;
      font-size: 13px;
      font-weight: 600;
      text-align: center;
    }}

    @media (max-width: 900px) {{
      .summary-strip {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
      .notes-grid {{ grid-template-columns: 1fr; }}
    }}

    @media (max-width: 600px) {{
      .page {{ padding: 20px 14px 36px; }}
      .card-grid {{ grid-template-columns: 1fr; }}
      .projection-row, .period-grid {{ grid-template-columns: 1fr; gap: 10px; }}
      .align-right {{ text-align: left; }}
      .kpi-primary-row {{ flex-direction: column; align-items: flex-start; }}
      .kpi-prior {{ text-align: left; }}
    }}
  </style>
</head>
<body>
  <div class="sample-banner" role="note">
    {SAMPLE_BANNER_TEXT} &mdash; {SAMPLE_ENTITY} portfolio demonstration. All values are fictional.
  </div>

  <main class="page">
    <header class="report-header">
      <div>
        <h1>{SAMPLE_ENTITY} Daily KPI Dashboard</h1>
        <p class="header-meta">
          As of <strong>{as_of_date.isoformat()}</strong>
          &middot; Active window: {window_start} to {window_end} ({ACTIVE_WINDOW_DAYS} days)
          &middot; Generated: {escape(generated_at_utc)}
        </p>
      </div>
      <div class="header-meta">
        {SAMPLE_BANNER_TEXT}
      </div>
    </header>

    <div class="summary-strip" aria-label="KPI status overview">
      <div class="summary-item">
        <span class="field-label">KPIs Tracked</span>
        <span class="summary-val">{len(summary_df)} across 3 areas</span>
      </div>
      <div class="summary-item">
        <span class="field-label">On Track vs Target</span>
        <span class="summary-val status-good">{on_track_count}</span>
      </div>
      <div class="summary-item">
        <span class="field-label">Watch (within 2%)</span>
        <span class="summary-val status-watch">{watch_count}</span>
      </div>
      <div class="summary-item">
        <span class="field-label">Off Target</span>
        <span class="summary-val status-bad">{off_target_count}</span>
      </div>
    </div>

    <div class="controls-bar">
      <div class="segmented" role="group" aria-label="Filter KPI area">
        <button type="button" data-filter="all" aria-pressed="true">All Areas</button>
        <button type="button" data-filter="sales" aria-pressed="false">Sales / Revenue</button>
        <button type="button" data-filter="operations" aria-pressed="false">Operations / Team</button>
        <button type="button" data-filter="finance" aria-pressed="false">Finance / Cost Control</button>
      </div>
      <div class="segmented" role="group" aria-label="Trend window">
        <button type="button" data-window="90" aria-pressed="true">90-Day Trend</button>
        <button type="button" data-window="30" aria-pressed="false">30-Day Trend</button>
      </div>
    </div>

    {''.join(area_sections_html)}

    <section aria-labelledby="summary-table-heading">
      <div class="section-head">
        <h2 id="summary-table-heading">Full KPI Summary Table</h2>
        <span class="section-sub">Mirrors output/kpi_summary.csv</span>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Area</th>
              <th>KPI</th>
              <th class="num">Latest</th>
              <th class="num">vs Prior Day</th>
              <th class="num">LY (YoY)</th>
              <th class="num">LQ (QoQ)</th>
              <th class="num">LM (MoM)</th>
              <th class="num">Month-End Proj.</th>
              <th class="num">Monthly Target</th>
              <th class="num">Var vs Target</th>
            </tr>
          </thead>
          <tbody>
            {''.join(table_rows_html)}
          </tbody>
        </table>
      </div>
    </section>

    <section class="notes-grid" aria-label="Methodology and data quality">
      <div class="note-box">
        <h3>Calculation &amp; Projection Rules</h3>
        <ul>
          <li><strong>LY / LQ / LM:</strong> Same calendar day 12 months, 3 months, and 1 month prior to {as_of_date.isoformat()}.</li>
          <li><strong>Variance vs Prior Period:</strong> Latest day compared with the immediately preceding calendar day.</li>
          <li><strong>Month-End Projection (volume KPIs):</strong> Month-to-date total divided by elapsed days, multiplied by total calendar days in the month (run-rate extrapolation, no ML).</li>
          <li><strong>Month-End Projection (rate KPIs):</strong> Computed from month-to-date numerator and denominator totals (never by summing daily percentages).</li>
          <li><strong>Color Cues:</strong> Green indicates favorable performance and red indicates unfavorable performance. For <em>Daily Cost</em>, lower values are favorable.</li>
        </ul>
      </div>

      <div class="note-box">
        <h3>Data Cleaning Audit (Excel Sources)</h3>
        <table>
          <thead>
            <tr>
              <th>Workbook</th>
              <th class="num">Raw Rows</th>
              <th class="num">Dups Dropped</th>
              <th class="num">Non-Num Coerced</th>
              <th class="num">Days Filled</th>
            </tr>
          </thead>
          <tbody>
            {''.join(audit_rows_html)}
          </tbody>
        </table>
      </div>
    </section>

    <footer class="site-footer">
      <span>Author: Baohui Liang (GitHub @BaohuiLiang)</span>
      <span>As of {as_of_date.isoformat()} &middot; Generated {escape(generated_at_utc)}</span>
    </footer>
  </main>

  <div class="footer-sample" role="note">
    {SAMPLE_BANNER_TEXT} &mdash; Static HTML report generated from synthetic Excel inputs. No real business data.
  </div>

  <script>
    (function () {{
      var filterButtons = document.querySelectorAll('[data-filter]');
      var sections = document.querySelectorAll('.area-section');
      filterButtons.forEach(function (btn) {{
        btn.addEventListener('click', function () {{
          var target = btn.getAttribute('data-filter');
          filterButtons.forEach(function (b) {{
            b.setAttribute('aria-pressed', b === btn ? 'true' : 'false');
          }});
          sections.forEach(function (sec) {{
            var show = target === 'all' || sec.getAttribute('data-area') === target;
            sec.hidden = !show;
          }});
        }});
      }});

      var windowButtons = document.querySelectorAll('[data-window]');
      windowButtons.forEach(function (btn) {{
        btn.addEventListener('click', function () {{
          var w = btn.getAttribute('data-window');
          windowButtons.forEach(function (b) {{
            b.setAttribute('aria-pressed', b === btn ? 'true' : 'false');
          }});
          document.querySelectorAll('.spark-90').forEach(function (el) {{
            el.hidden = w !== '90';
          }});
          document.querySelectorAll('.spark-30').forEach(function (el) {{
            el.hidden = w !== '30';
          }});
          document.querySelectorAll('.spark-window-label').forEach(function (el) {{
            el.textContent = w === '90' ? '90-day daily trend' : '30-day daily trend';
          }});
        }});
      }});
    }})();
  </script>
</body>
</html>
"""


def build_dashboard(
    data_dir: Path | str = Path("data"),
    output_dir: Path | str = Path("output"),
    generated_at_utc: str | None = None,
) -> tuple[Path, Path]:
    """Run the full pipeline and write output/kpi_summary.csv and output/index.html."""
    src_dir = Path(data_dir)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    daily_df, targets_df, cleaning_stats = load_and_clean(src_dir)
    summary_df, as_of_date = compute_kpi_summary(daily_df, targets_df)

    csv_path = out_dir / "kpi_summary.csv"
    summary_df.to_csv(csv_path, index=False)

    timestamp = generated_at_utc or datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    html_content = render_html(
        summary_df=summary_df,
        daily_df=daily_df,
        cleaning_stats=cleaning_stats,
        as_of_date=as_of_date,
        generated_at_utc=timestamp,
    )
    html_path = out_dir / "index.html"
    html_path.write_text(html_content, encoding="utf-8")

    return csv_path, html_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Build daily KPI CSV summary and static HTML dashboard.")
    parser.add_argument(
        "--data-dir",
        type=Path,
        default=Path("data"),
        help="Input directory containing Excel workbooks (default: data).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("output"),
        help="Output directory for kpi_summary.csv and index.html (default: output).",
    )
    args = parser.parse_args()
    csv_path, html_path = build_dashboard(data_dir=args.data_dir, output_dir=args.output_dir)
    print(f"Wrote KPI summary: {csv_path}")
    print(f"Wrote static dashboard: {html_path}")


if __name__ == "__main__":
    main()
