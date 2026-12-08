"""Smoke and integrity tests for the KPI dashboard sample pipeline.

Author: Baohui Liang (GitHub @BaohuiLiang)
"""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pandas as pd

from src.build_dashboard import build_dashboard, compute_kpi_summary, load_and_clean
from src.generate_sample_data import SAMPLE_LABEL, SEED, generate_all


def test_generator_reproducible_and_labelled(tmp_path: Path) -> None:
    run_a = tmp_path / "run_a"
    run_b = tmp_path / "run_b"

    paths_a = generate_all(output_dir=run_a, seed=SEED)
    paths_b = generate_all(output_dir=run_b, seed=SEED)

    expected_files = {"sales", "operations", "finance", "targets"}
    assert set(paths_a.keys()) == expected_files

    for key in expected_files:
        file_a = paths_a[key]
        file_b = paths_b[key]
        assert file_a.exists() and file_a.stat().st_size > 0
        # Byte-for-byte reproducibility check
        assert file_a.read_bytes() == file_b.read_bytes(), f"{key}.xlsx differed across runs"

        # Verify visible SAMPLE label in cell A1
        wb = openpyxl.load_workbook(file_a, read_only=True)
        ws = wb.active
        banner = str(ws["A1"].value or "")
        wb.close()
        assert SAMPLE_LABEL in banner


def test_end_to_end_pipeline_outputs(tmp_path: Path) -> None:
    data_dir = tmp_path / "data"
    out_dir = tmp_path / "output"

    generate_all(output_dir=data_dir, seed=SEED)
    csv_path, html_path = build_dashboard(data_dir=data_dir, output_dir=out_dir)

    assert csv_path.exists() and csv_path.stat().st_size > 0
    assert html_path.exists() and html_path.stat().st_size > 0

    summary = pd.read_csv(csv_path)
    required_cols = {
        "area",
        "kpi_key",
        "kpi_label",
        "latest_value",
        "ly",
        "lq",
        "lm",
        "var_target_abs",
        "var_target_pct",
        "var_prior_abs",
        "var_prior_pct",
        "projected_month_end",
        "monthly_target",
    }
    assert required_cols.issubset(set(summary.columns))

    expected_areas = {
        "Sales / Revenue",
        "Operations / Team",
        "Finance / Cost Control",
    }
    assert set(summary["area"].unique()) == expected_areas
    for area in expected_areas:
        assert len(summary[summary["area"] == area]) >= 2

    # Ensure no NaN values remain in key computed fields
    for col in ["latest_value", "ly", "lq", "lm", "var_target_abs", "var_target_pct", "var_prior_abs", "var_prior_pct"]:
        assert summary[col].notna().all(), f"Found NaN in {col}"

    html = html_path.read_text(encoding="utf-8")
    assert "SAMPLE" in html
    assert SAMPLE_LABEL in html
    for area in expected_areas:
        assert area in html
    assert "LY (Last Year)" in html
    assert "LQ (Last Quarter)" in html
    assert "LM (Last Month)" in html
    assert "Month-End Projection" in html
    # Static file check: no external CDN stylesheets or scripts
    assert "cdn.jsdelivr.net" not in html
    assert "unpkg.com" not in html
    assert "fonts.googleapis.com" not in html


def test_rate_kpi_projection_and_cost_polarity(tmp_path: Path) -> None:
    data_dir = tmp_path / "data"
    generate_all(output_dir=data_dir, seed=SEED)
    daily_df, targets_df, stats = load_and_clean(data_dir)
    summary_df, _ = compute_kpi_summary(daily_df, targets_df)

    # Confirm deliberate data quality defects were detected and cleaned
    assert sum(s["duplicates_dropped"] for s in stats) == 6
    assert sum(s["non_numeric_coerced"] for s in stats) == 6
    assert sum(s["missing_days_added"] for s in stats) == 6

    # Rate KPIs must be projected from MTD totals (staying in 0..100%), not summed daily rates
    for rate_key in ("on_time_rate_pct", "gross_margin_pct"):
        row = summary_df[summary_df["kpi_key"] == rate_key].iloc[0]
        assert 0.0 < float(row["projected_month_end"]) < 100.0
        assert round(float(row["projected_month_end"]), 2) == round(float(row["mtd_value"]), 2)

    # Daily cost must be lower-is-better
    cost_row = summary_df[summary_df["kpi_key"] == "daily_cost"].iloc[0]
    assert bool(cost_row["higher_is_better"]) is False
