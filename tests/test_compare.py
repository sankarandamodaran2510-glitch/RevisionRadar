"""Unit and integration tests for RevisionRadar."""

from __future__ import annotations

import json
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SRC_DIR = PROJECT_ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from revisionradar.compare import (  # noqa: E402
    LoadedSeries,
    SeriesMetadata,
    compare_files,
    compare_series,
    load_series,
    main,
    write_reports,
)

RAW_VINTAGE = PROJECT_ROOT / "data" / "raw" / "GDPC1_2.xlsx"
RAW_LATEST = PROJECT_ROOT / "data" / "raw" / "GDPC1.csv"


def _make_loaded_series(
    dates: list[str],
    values: list[float],
    label: str,
    series_id: str = "TEST",
) -> LoadedSeries:
    df = pd.DataFrame(
        {
            "observation_date": pd.to_datetime(dates),
            "value": [float(v) for v in values],
        }
    )
    meta = SeriesMetadata(
        series_id=series_id,
        label=label,
        source_path=f"{label}.csv",
        row_count=len(df),
        start_date=dates[0],
        end_date=dates[-1],
    )
    return LoadedSeries(data=df, metadata=meta)


def test_load_real_gdpc1_datasets() -> None:
    vintage = load_series(RAW_VINTAGE)
    latest = load_series(RAW_LATEST)

    assert vintage.metadata.series_id == "GDPC1"
    assert vintage.metadata.vintage_date == "2020-01-30"
    assert vintage.metadata.units == "Billions of Chained 2012 Dollars"
    assert vintage.metadata.frequency == "Quarterly"
    assert vintage.metadata.row_count == 292
    assert vintage.metadata.start_date == "1947-01-01"
    assert vintage.metadata.end_date == "2019-10-01"

    assert latest.metadata.series_id == "GDPC1"
    assert latest.metadata.row_count == 319
    assert latest.metadata.start_date == "1947-01-01"
    assert latest.metadata.end_date == "2026-07-01"


def test_compare_real_gdpc1_datasets() -> None:
    result = compare_files(RAW_VINTAGE, RAW_LATEST, top_n=10)
    cov = result.summary["coverage"]
    reb = result.summary["rebasing"]
    saar = result.summary["growth_metrics"]["qoq_saar"]

    assert cov["matched_count"] == 292
    assert cov["latest_only_count"] == 27
    assert cov["vintage_only_count"] == 0
    assert cov["latest_only_start"] == "2020-01-01"
    assert cov["latest_only_end"] == "2026-07-01"

    assert reb["rebasing_likely"] is True
    assert 1.07 < reb["median_level_ratio"] < 1.08

    assert saar["count"] == 291
    assert result.summary["top_revisions"][0]["observation_date"] == "2019-07-01"
    assert result.summary["top_revisions"][0]["qoq_saar_revision_pp"] == pytest.approx(
        2.659278, abs=1e-4
    )
    assert len(result.summary["top_revisions"]) == 10


def test_pure_proportional_rebasing_preserves_growth_rates() -> None:
    dates = ["2018-01-01", "2018-04-01", "2018-07-01", "2018-10-01", "2019-01-01"]
    base_vals = [100.0, 101.0, 103.02, 104.0502, 106.131204]
    rebased_vals = [v * 1.125 for v in base_vals]

    vintage = _make_loaded_series(dates, base_vals, label="vintage")
    latest = _make_loaded_series(dates, rebased_vals, label="latest")
    result = compare_series(vintage, latest)

    assert result.summary["rebasing"]["rebasing_likely"] is True
    assert result.summary["rebasing"]["median_level_ratio"] == pytest.approx(1.125)
    assert result.summary["level_metrics"]["rebased_mae_pct"] == pytest.approx(0.0, abs=1e-9)
    assert result.summary["growth_metrics"]["qoq"]["mae_pp"] == pytest.approx(0.0, abs=1e-9)
    assert result.summary["growth_metrics"]["qoq_saar"]["mae_pp"] == pytest.approx(0.0, abs=1e-9)
    assert result.summary["growth_metrics"]["yoy"]["mae_pp"] == pytest.approx(0.0, abs=1e-9)


def test_growth_revision_and_sign_flip_detection() -> None:
    dates = ["2020-01-01", "2020-04-01", "2020-07-01", "2020-10-01"]
    # 2020-04-01: +1% QoQ -> ~+4.0604% SAAR in vintage vs -1% QoQ -> ~-3.9404% SAAR in latest
    vintage = _make_loaded_series(dates, [100.0, 101.0, 102.01, 103.0301], label="vintage")
    latest = _make_loaded_series(dates, [100.0, 99.0, 99.99, 100.9899], label="latest")
    result = compare_series(vintage, latest)

    saar_stats = result.summary["growth_metrics"]["qoq_saar"]
    assert saar_stats["sign_flips"] == 1

    matched = result.matched.set_index("observation_date")
    flip_row = matched.loc[pd.Timestamp("2020-04-01")]
    expected_v_saar = ((101.0 / 100.0) ** 4 - 1.0) * 100.0
    expected_l_saar = ((99.0 / 100.0) ** 4 - 1.0) * 100.0
    assert bool(flip_row["qoq_saar_sign_flip"]) is True
    assert flip_row["qoq_saar_revision_pp"] == pytest.approx(expected_l_saar - expected_v_saar)
    assert bool(matched.loc[pd.Timestamp("2020-07-01"), "qoq_saar_sign_flip"]) is False


def test_missing_quarter_gap_does_not_compute_false_qoq() -> None:
    dates = ["2020-01-01", "2020-04-01", "2020-10-01", "2021-01-01"]
    vals = [100.0, 102.0, 108.0, 110.16]
    vintage = _make_loaded_series(dates, vals, label="vintage")
    latest = _make_loaded_series(dates, vals, label="latest")

    result = compare_series(vintage, latest)
    matched = result.matched.set_index("observation_date")

    assert pd.isna(matched.loc[pd.Timestamp("2020-10-01"), "latest_qoq_pct"])
    assert pd.isna(matched.loc[pd.Timestamp("2020-10-01"), "latest_qoq_saar_pct"])
    assert matched.loc[pd.Timestamp("2021-01-01"), "latest_qoq_pct"] == pytest.approx(2.0)


def test_excel_readme_parsing_and_error_cases(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "sample_vintage.xlsx"
    wb = openpyxl.Workbook()
    readme = wb.active
    readme.title = "README"
    readme.append(["Series ID: CPIAUCSL"])
    readme.append(["Units"])
    readme.append(["Index 1982-1984=100"])
    readme.append(["Vintage Dates Specified:"])
    readme.append(["2024-05-15"])

    data_ws = wb.create_sheet("Vintages Starting 2024-05-15")
    data_ws.append(["observation_date", "CPIAUCSL_20240515"])
    data_ws.append([datetime(2024, 1, 1), 309.685])
    data_ws.append([datetime(2024, 4, 1), 313.207])
    wb.save(xlsx_path)
    wb.close()

    loaded = load_series(xlsx_path)
    assert loaded.metadata.series_id == "CPIAUCSL"
    assert loaded.metadata.vintage_date == "2024-05-15"
    assert loaded.metadata.units == "Index 1982-1984=100"
    assert loaded.metadata.row_count == 2

    dup_csv = tmp_path / "dup.csv"
    dup_csv.write_text(
        "observation_date,VAL\n2020-01-01,10\n2020-01-01,11\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="Duplicate observation dates"):
        load_series(dup_csv)

    with pytest.raises(FileNotFoundError):
        load_series(tmp_path / "missing.csv")

    bad_ext = tmp_path / "notes.txt"
    bad_ext.write_text("hello", encoding="utf-8")
    with pytest.raises(ValueError, match="Unsupported dataset extension"):
        load_series(bad_ext)


def test_write_reports_and_cli_execution(tmp_path: Path) -> None:
    result = compare_files(RAW_VINTAGE, RAW_LATEST, top_n=5)
    written = write_reports(result, output_dir=tmp_path / "out_reports", generate_plots=True)

    assert set(written.keys()) == {"csv", "json", "markdown", "plot"}
    for path in written.values():
        assert path.exists()
        assert path.stat().st_size > 0

    summary_data = json.loads(written["json"].read_text(encoding="utf-8"))
    assert summary_data["coverage"]["matched_count"] == 292
    assert len(summary_data["top_revisions"]) == 5

    cli_out = tmp_path / "cli_reports"
    exit_code = main(
        [
            "--vintage",
            str(RAW_VINTAGE),
            "--latest",
            str(RAW_LATEST),
            "--output-dir",
            str(cli_out),
            "--top-n",
            "3",
            "--no-plots",
        ]
    )
    assert exit_code == 0
    assert (cli_out / "revision_comparison.csv").exists()
    assert (cli_out / "revision_summary.json").exists()
    assert (cli_out / "revision_report.md").exists()
    assert not (cli_out / "revision_overview.png").exists()
