"""Core dataset loading, vintage comparison, and reporting utilities for RevisionRadar."""

from __future__ import annotations

import argparse
import json
import math
import re
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd

_DEFAULT_ROOT = Path(__file__).resolve().parents[2]
_DEFAULT_VINTAGE_PATH = _DEFAULT_ROOT / "data" / "raw" / "GDPC1_2.xlsx"
_DEFAULT_LATEST_PATH = _DEFAULT_ROOT / "data" / "raw" / "GDPC1.csv"
_DEFAULT_REPORTS_DIR = _DEFAULT_ROOT / "reports"

_DATE_COLUMN_CANDIDATES = ("observation_date", "date", "period", "quarter")


@dataclass(frozen=True)
class SeriesMetadata:
    """Metadata describing a single macroeconomic time-series release or vintage."""

    series_id: str
    label: str
    source_path: str
    vintage_date: str | None = None
    title: str | None = None
    units: str | None = None
    frequency: str | None = None
    seasonal_adjustment: str | None = None
    row_count: int = 0
    start_date: str | None = None
    end_date: str | None = None

    def to_dict(self) -> dict[str, Any]:
        """Return a JSON-serializable dictionary representation."""
        return asdict(self)


@dataclass(frozen=True)
class LoadedSeries:
    """Normalized observation series paired with its extracted metadata."""

    data: pd.DataFrame
    metadata: SeriesMetadata


@dataclass(frozen=True)
class ComparisonResult:
    """Full vintage-vs-latest comparison table, metadata, and summary diagnostics."""

    vintage_meta: SeriesMetadata
    latest_meta: SeriesMetadata
    aligned: pd.DataFrame
    summary: dict[str, Any]

    @property
    def matched(self) -> pd.DataFrame:
        """Return rows present in both the vintage and latest datasets."""
        return self.aligned[self.aligned["presence"] == "matched"].copy()

    @property
    def latest_only(self) -> pd.DataFrame:
        """Return rows added in the latest dataset that were absent from the vintage."""
        return self.aligned[self.aligned["presence"] == "latest_only"].copy()

    @property
    def vintage_only(self) -> pd.DataFrame:
        """Return rows present only in the vintage dataset."""
        return self.aligned[self.aligned["presence"] == "vintage_only"].copy()


def _clean_text(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    return text if text else None


def _extract_vintage_date_hint(*candidates: str | None) -> str | None:
    for text in candidates:
        if not text:
            continue
        iso_match = re.search(r"(\d{4}-\d{2}-\d{2})", text)
        if iso_match:
            return iso_match.group(1)
        compact_match = re.search(r"(\d{4})(\d{2})(\d{2})", text)
        if compact_match:
            y, m, d = compact_match.groups()
            return f"{y}-{m}-{d}"
    return None


def _parse_alfred_readme(rows: list[tuple[Any, ...]]) -> dict[str, str | None]:
    """Extract metadata fields from an ALFRED Excel README worksheet."""
    meta: dict[str, str | None] = {
        "series_id": None,
        "title": None,
        "units": None,
        "frequency": None,
        "seasonal_adjustment": None,
        "vintage_date": None,
    }
    section_map = {
        "Title": "title",
        "Units": "units",
        "Frequency": "frequency",
        "Seasonal Adjustment": "seasonal_adjustment",
        "Vintage Dates Specified:": "vintage_date",
    }

    pending_key: str | None = None
    for row in rows:
        first_cell = _clean_text(row[0] if row else None)
        if first_cell is None:
            continue

        if first_cell.startswith("Series ID:"):
            meta["series_id"] = _clean_text(first_cell.split(":", 1)[1])
            pending_key = None
            continue

        if first_cell in section_map:
            pending_key = section_map[first_cell]
            continue

        if pending_key is not None:
            meta[pending_key] = first_cell
            pending_key = None

    return meta


def _resolve_columns(
    columns: list[Any],
    date_col: str | None,
    value_col: str | None,
) -> tuple[str, str]:
    col_names = [str(c) for c in columns]
    lower_lookup = {str(c).strip().lower(): str(c) for c in columns}

    resolved_date = date_col
    if resolved_date is None:
        for candidate in _DATE_COLUMN_CANDIDATES:
            if candidate in lower_lookup:
                resolved_date = lower_lookup[candidate]
                break
        if resolved_date is None and col_names:
            resolved_date = col_names[0]

    if resolved_date not in col_names:
        raise ValueError(f"Date column '{resolved_date}' not found in columns: {col_names}")

    resolved_value = value_col
    if resolved_value is None:
        remaining = [c for c in col_names if c != resolved_date]
        if len(remaining) != 1:
            raise ValueError(
                f"Expected a single value column besides '{resolved_date}', found: {remaining}"
            )
        resolved_value = remaining[0]
    elif resolved_value not in col_names:
        raise ValueError(f"Value column '{resolved_value}' not found in columns: {col_names}")

    return resolved_date, resolved_value


def _normalize_series_df(
    raw_df: pd.DataFrame,
    date_col: str | None = None,
    value_col: str | None = None,
) -> tuple[pd.DataFrame, str, str]:
    """Validate, clean, and sort a two-column macroeconomic observation table."""
    if raw_df.empty:
        raise ValueError("Input dataset contains no rows.")

    raw_df = raw_df.copy()
    raw_df.columns = [str(c).strip() for c in raw_df.columns]
    resolved_date, resolved_value = _resolve_columns(list(raw_df.columns), date_col, value_col)

    df = pd.DataFrame(
        {
            "observation_date": pd.to_datetime(raw_df[resolved_date], errors="raise"),
            "value": pd.to_numeric(raw_df[resolved_value], errors="coerce"),
        }
    )
    df = df.dropna(subset=["observation_date", "value"]).sort_values("observation_date")

    if df["observation_date"].duplicated().any():
        dups = df.loc[df["observation_date"].duplicated(), "observation_date"].dt.strftime(
            "%Y-%m-%d"
        )
        raise ValueError(f"Duplicate observation dates detected: {dups.tolist()[:5]}")

    df = df.reset_index(drop=True)
    if df.empty:
        raise ValueError("No valid numeric observations remain after cleaning.")

    df["value"] = df["value"].astype("float64")
    return df, resolved_date, resolved_value


def load_csv_series(
    path: Path | str,
    date_col: str | None = None,
    value_col: str | None = None,
    label: str | None = None,
) -> LoadedSeries:
    """Load a FRED-style CSV series into a normalized LoadedSeries."""
    file_path = Path(path)
    if not file_path.exists():
        raise FileNotFoundError(f"CSV dataset not found: {file_path}")

    raw_df = pd.read_csv(file_path)
    df, _, resolved_value = _normalize_series_df(raw_df, date_col=date_col, value_col=value_col)

    series_id = resolved_value.split("_", 1)[0] if "_" in resolved_value else resolved_value
    vintage_date = _extract_vintage_date_hint(resolved_value, file_path.stem)
    meta = SeriesMetadata(
        series_id=series_id,
        label=label or f"latest ({resolved_value})",
        source_path=str(file_path),
        vintage_date=vintage_date,
        row_count=len(df),
        start_date=df["observation_date"].iloc[0].strftime("%Y-%m-%d"),
        end_date=df["observation_date"].iloc[-1].strftime("%Y-%m-%d"),
    )
    return LoadedSeries(data=df, metadata=meta)


def load_excel_series(
    path: Path | str,
    sheet_name: str | int | None = None,
    date_col: str | None = None,
    value_col: str | None = None,
    label: str | None = None,
) -> LoadedSeries:
    """Load an ALFRED/FRED Excel workbook, extracting README metadata when present."""
    file_path = Path(path)
    if not file_path.exists():
        raise FileNotFoundError(f"Excel dataset not found: {file_path}")

    readme_meta: dict[str, str | None] = {}
    target_sheet: str | int

    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    try:
        sheet_names = list(wb.sheetnames)
        if "README" in sheet_names:
            readme_rows = list(wb["README"].iter_rows(values_only=True))
            readme_meta = _parse_alfred_readme(readme_rows)

        if sheet_name is not None:
            target_sheet = sheet_name
        else:
            non_readme = [name for name in sheet_names if name.upper() != "README"]
            if not non_readme:
                raise ValueError(f"No data worksheet found in {file_path}; sheets={sheet_names}")
            selected = non_readme[0]
            for name in non_readme:
                first_row = next(wb[name].iter_rows(values_only=True), None)
                if first_row:
                    headers = {str(cell).strip().lower() for cell in first_row if cell is not None}
                    if headers & set(_DATE_COLUMN_CANDIDATES):
                        selected = name
                        break
            target_sheet = selected
    finally:
        wb.close()

    raw_df = pd.read_excel(file_path, sheet_name=target_sheet, engine="openpyxl")
    df, _, resolved_value = _normalize_series_df(raw_df, date_col=date_col, value_col=value_col)

    vintage_date = readme_meta.get("vintage_date") or _extract_vintage_date_hint(
        str(target_sheet), resolved_value, file_path.stem
    )
    series_id = readme_meta.get("series_id") or (
        resolved_value.split("_", 1)[0] if "_" in resolved_value else resolved_value
    )
    default_label = f"vintage_{vintage_date}" if vintage_date else f"vintage ({resolved_value})"

    meta = SeriesMetadata(
        series_id=series_id,
        label=label or default_label,
        source_path=str(file_path),
        vintage_date=vintage_date,
        title=readme_meta.get("title"),
        units=readme_meta.get("units"),
        frequency=readme_meta.get("frequency"),
        seasonal_adjustment=readme_meta.get("seasonal_adjustment"),
        row_count=len(df),
        start_date=df["observation_date"].iloc[0].strftime("%Y-%m-%d"),
        end_date=df["observation_date"].iloc[-1].strftime("%Y-%m-%d"),
    )
    return LoadedSeries(data=df, metadata=meta)


def load_series(path: Path | str, **kwargs: Any) -> LoadedSeries:
    """Dispatch dataset loading based on file extension (.csv or .xlsx/.xls)."""
    file_path = Path(path)
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        return load_csv_series(file_path, **kwargs)
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return load_excel_series(file_path, **kwargs)
    raise ValueError(f"Unsupported dataset extension '{suffix}' for {file_path}")


def _infer_periods_per_year(dates: pd.Series) -> int:
    if len(dates) < 2:
        return 4
    median_days = dates.diff().dropna().dt.days.median()
    if pd.isna(median_days):
        return 4
    if median_days <= 45:
        return 12
    if median_days <= 120:
        return 4
    return 1


def _period_index(dates: pd.Series, periods_per_year: int) -> pd.Series:
    if periods_per_year == 4:
        return dates.dt.year * 4 + (dates.dt.month - 1) // 3
    if periods_per_year == 12:
        return dates.dt.year * 12 + (dates.dt.month - 1)
    return dates.dt.year


def compute_growth_metrics(
    df: pd.DataFrame,
    prefix: str,
    periods_per_year: int | None = None,
) -> pd.DataFrame:
    """Compute level, period-over-period %, annualized SAAR %, and YoY % on one series."""
    ordered = df.sort_values("observation_date").reset_index(drop=True)
    ppy = periods_per_year or _infer_periods_per_year(ordered["observation_date"])
    p_idx = _period_index(ordered["observation_date"], ppy)

    vals = ordered["value"]
    if p_idx.is_unique:
        val_map = pd.Series(vals.to_numpy(), index=p_idx.to_numpy())
        prev_period = (p_idx - 1).map(val_map)
        prev_year = (p_idx - ppy).map(val_map)
    else:
        prev_period = vals.shift(1)
        prev_year = vals.shift(ppy)

    valid_prev = prev_period.notna() & (prev_period > 0) & (vals > 0)
    valid_yoy = prev_year.notna() & (prev_year > 0) & (vals > 0)

    qoq_pct = pd.Series(
        np.where(valid_prev, (vals / prev_period - 1.0) * 100.0, np.nan),
        index=ordered.index,
        dtype="float64",
    )
    qoq_saar_pct = pd.Series(
        np.where(valid_prev, ((vals / prev_period) ** ppy - 1.0) * 100.0, np.nan),
        index=ordered.index,
        dtype="float64",
    )
    yoy_pct = pd.Series(
        np.where(valid_yoy, (vals / prev_year - 1.0) * 100.0, np.nan),
        index=ordered.index,
        dtype="float64",
    )

    return pd.DataFrame(
        {
            "observation_date": ordered["observation_date"],
            f"{prefix}_level": vals.astype("float64"),
            f"{prefix}_qoq_pct": qoq_pct,
            f"{prefix}_qoq_saar_pct": qoq_saar_pct,
            f"{prefix}_yoy_pct": yoy_pct,
        }
    )


def _clean_float(val: Any) -> float | None:
    if val is None or pd.isna(val):
        return None
    f = float(val)
    return f if math.isfinite(f) else None


def _clean_json_value(obj: Any) -> Any:
    if isinstance(obj, dict):
        return {k: _clean_json_value(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_clean_json_value(v) for v in obj]
    if isinstance(obj, (np.bool_, bool)):
        return bool(obj)
    if isinstance(obj, (np.integer, int)):
        return int(obj)
    if isinstance(obj, (np.floating, float)):
        return _clean_float(obj)
    if isinstance(obj, pd.Timestamp):
        return obj.strftime("%Y-%m-%d")
    return obj


def _summarize_revision_metric(
    df: pd.DataFrame,
    vintage_col: str,
    latest_col: str,
    diff_col: str,
    thresholds: tuple[float, ...],
) -> dict[str, Any]:
    """Compute standardized error, bias, correlation, and extreme metrics for one revision."""
    valid = df.dropna(subset=[diff_col])
    if valid.empty:
        return {
            "count": 0,
            "mean_revision_pp": None,
            "median_revision_pp": None,
            "mae_pp": None,
            "rmse_pp": None,
            "std_pp": None,
            "max_abs_revision_pp": None,
            "correlation": None,
            "sign_flips": 0,
            "threshold_counts": {f"gt_{str(t).replace('.', '_')}pp": 0 for t in thresholds},
            "largest_upward": None,
            "largest_downward": None,
        }

    diffs = valid[diff_col]
    abs_diffs = diffs.abs()
    has_variance = (
        len(valid) >= 2
        and valid[vintage_col].std(ddof=1) > 0
        and valid[latest_col].std(ddof=1) > 0
    )
    corr = valid[vintage_col].corr(valid[latest_col]) if has_variance else np.nan
    flips = int(((valid[vintage_col] * valid[latest_col]) < 0).sum())

    max_idx = diffs.idxmax()
    min_idx = diffs.idxmin()

    return {
        "count": int(len(valid)),
        "mean_revision_pp": float(diffs.mean()),
        "median_revision_pp": float(diffs.median()),
        "mae_pp": float(abs_diffs.mean()),
        "rmse_pp": float(np.sqrt(np.mean(diffs.to_numpy() ** 2))),
        "std_pp": float(diffs.std(ddof=1)) if len(valid) > 1 else 0.0,
        "max_abs_revision_pp": float(abs_diffs.max()),
        "correlation": _clean_float(corr),
        "sign_flips": flips,
        "threshold_counts": {
            f"gt_{str(t).replace('.', '_')}pp": int((abs_diffs > t).sum()) for t in thresholds
        },
        "largest_upward": {
            "observation_date": valid.loc[max_idx, "observation_date"].strftime("%Y-%m-%d"),
            "vintage_value": float(valid.loc[max_idx, vintage_col]),
            "latest_value": float(valid.loc[max_idx, latest_col]),
            "revision_pp": float(valid.loc[max_idx, diff_col]),
        },
        "largest_downward": {
            "observation_date": valid.loc[min_idx, "observation_date"].strftime("%Y-%m-%d"),
            "vintage_value": float(valid.loc[min_idx, vintage_col]),
            "latest_value": float(valid.loc[min_idx, latest_col]),
            "revision_pp": float(valid.loc[min_idx, diff_col]),
        },
    }


def _build_decade_breakdown(matched: pd.DataFrame) -> list[dict[str, Any]]:
    if matched.empty:
        return []
    grouped = matched.assign(decade=(matched["observation_date"].dt.year // 10) * 10).groupby(
        "decade", sort=True
    )
    rows: list[dict[str, Any]] = []
    for decade, group in grouped:
        saar = group["qoq_saar_revision_pp"].dropna()
        rows.append(
            {
                "decade": f"{int(decade)}s",
                "matched_quarters": int(len(group)),
                "mean_level_ratio": _clean_float(group["level_ratio"].mean()),
                "rebased_level_mae_pct": _clean_float(group["rebased_level_pct_diff"].abs().mean()),
                "qoq_saar_count": int(len(saar)),
                "qoq_saar_mean_bias_pp": _clean_float(saar.mean()) if not saar.empty else None,
                "qoq_saar_mae_pp": _clean_float(saar.abs().mean()) if not saar.empty else None,
                "qoq_saar_max_abs_pp": _clean_float(saar.abs().max()) if not saar.empty else None,
            }
        )
    return rows


def _build_top_revisions(matched: pd.DataFrame, top_n: int) -> list[dict[str, Any]]:
    if matched.empty or top_n <= 0:
        return []

    with_saar = matched.dropna(subset=["qoq_saar_revision_pp"])
    if not with_saar.empty:
        ranked = with_saar.assign(_abs_rank=with_saar["qoq_saar_revision_pp"].abs()).sort_values(
            "_abs_rank", ascending=False
        )
    else:
        ranked = matched.assign(_abs_rank=matched["level_pct_diff"].abs()).sort_values(
            "_abs_rank", ascending=False
        )

    records: list[dict[str, Any]] = []
    for _, row in ranked.head(top_n).iterrows():
        records.append(
            {
                "observation_date": row["observation_date"].strftime("%Y-%m-%d"),
                "vintage_level": _clean_float(row["vintage_level"]),
                "latest_level": _clean_float(row["latest_level"]),
                "level_ratio": _clean_float(row["level_ratio"]),
                "rebased_level_pct_diff": _clean_float(row["rebased_level_pct_diff"]),
                "vintage_qoq_saar_pct": _clean_float(row["vintage_qoq_saar_pct"]),
                "latest_qoq_saar_pct": _clean_float(row["latest_qoq_saar_pct"]),
                "qoq_saar_revision_pp": _clean_float(row["qoq_saar_revision_pp"]),
                "qoq_saar_revision_bps": _clean_float(row["qoq_saar_revision_bps"]),
                "yoy_revision_pp": _clean_float(row["yoy_revision_pp"]),
            }
        )
    return records


def compare_series(
    vintage: LoadedSeries,
    latest: LoadedSeries,
    top_n: int = 15,
    periods_per_year: int | None = None,
) -> ComparisonResult:
    """Align two series vintages and compute level, rebased-level, and growth-rate revisions."""
    vintage_metrics = compute_growth_metrics(
        vintage.data, prefix="vintage", periods_per_year=periods_per_year
    )
    latest_metrics = compute_growth_metrics(
        latest.data, prefix="latest", periods_per_year=periods_per_year
    )

    aligned = pd.merge(vintage_metrics, latest_metrics, on="observation_date", how="outer")
    aligned = aligned.sort_values("observation_date").reset_index(drop=True)

    has_v = aligned["vintage_level"].notna()
    has_l = aligned["latest_level"].notna()
    aligned["presence"] = np.select(
        [has_v & has_l, has_l & ~has_v],
        ["matched", "latest_only"],
        default="vintage_only",
    )

    is_matched = aligned["presence"] == "matched"
    valid_ratio = is_matched & (aligned["vintage_level"] != 0)

    aligned["level_diff"] = np.where(
        is_matched, aligned["latest_level"] - aligned["vintage_level"], np.nan
    )
    aligned["level_ratio"] = np.where(
        valid_ratio, aligned["latest_level"] / aligned["vintage_level"], np.nan
    )
    aligned["level_pct_diff"] = np.where(
        valid_ratio, (aligned["level_ratio"] - 1.0) * 100.0, np.nan
    )

    median_ratio = float(aligned.loc[valid_ratio, "level_ratio"].median()) if valid_ratio.any() else np.nan
    aligned["vintage_rebased_level"] = np.where(
        is_matched & np.isfinite(median_ratio),
        aligned["vintage_level"] * median_ratio,
        np.nan,
    )
    aligned["rebased_level_diff"] = np.where(
        is_matched & np.isfinite(median_ratio),
        aligned["latest_level"] - aligned["vintage_rebased_level"],
        np.nan,
    )
    aligned["rebased_level_pct_diff"] = np.where(
        valid_ratio & np.isfinite(median_ratio) & (aligned["vintage_rebased_level"] != 0),
        (aligned["latest_level"] / aligned["vintage_rebased_level"] - 1.0) * 100.0,
        np.nan,
    )

    aligned["qoq_revision_pp"] = np.where(
        is_matched, aligned["latest_qoq_pct"] - aligned["vintage_qoq_pct"], np.nan
    )
    aligned["qoq_saar_revision_pp"] = np.where(
        is_matched, aligned["latest_qoq_saar_pct"] - aligned["vintage_qoq_saar_pct"], np.nan
    )
    aligned["qoq_saar_revision_bps"] = aligned["qoq_saar_revision_pp"] * 100.0
    aligned["yoy_revision_pp"] = np.where(
        is_matched, aligned["latest_yoy_pct"] - aligned["vintage_yoy_pct"], np.nan
    )
    aligned["qoq_saar_sign_flip"] = (
        is_matched
        & aligned["vintage_qoq_saar_pct"].notna()
        & aligned["latest_qoq_saar_pct"].notna()
        & ((aligned["vintage_qoq_saar_pct"] * aligned["latest_qoq_saar_pct"]) < 0)
    )

    matched_df = aligned[is_matched]
    latest_only_df = aligned[aligned["presence"] == "latest_only"]
    vintage_only_df = aligned[aligned["presence"] == "vintage_only"]

    ratios = matched_df["level_ratio"].dropna()
    mean_ratio = float(ratios.mean()) if not ratios.empty else None
    std_ratio = float(ratios.std(ddof=1)) if len(ratios) > 1 else 0.0
    min_ratio = float(ratios.min()) if not ratios.empty else None
    max_ratio = float(ratios.max()) if not ratios.empty else None
    rebasing_likely = bool(
        not ratios.empty
        and (
            (min_ratio is not None and min_ratio > 1.01)
            or (max_ratio is not None and max_ratio < 0.99)
        )
    )

    raw_level_diffs = matched_df["level_diff"].dropna()
    rebased_pct_diffs = matched_df["rebased_level_pct_diff"].dropna()

    summary: dict[str, Any] = {
        "vintage": vintage.metadata.to_dict(),
        "latest": latest.metadata.to_dict(),
        "coverage": {
            "total_aligned_observations": int(len(aligned)),
            "matched_count": int(len(matched_df)),
            "matched_start": (
                matched_df["observation_date"].iloc[0].strftime("%Y-%m-%d")
                if not matched_df.empty
                else None
            ),
            "matched_end": (
                matched_df["observation_date"].iloc[-1].strftime("%Y-%m-%d")
                if not matched_df.empty
                else None
            ),
            "latest_only_count": int(len(latest_only_df)),
            "latest_only_start": (
                latest_only_df["observation_date"].iloc[0].strftime("%Y-%m-%d")
                if not latest_only_df.empty
                else None
            ),
            "latest_only_end": (
                latest_only_df["observation_date"].iloc[-1].strftime("%Y-%m-%d")
                if not latest_only_df.empty
                else None
            ),
            "vintage_only_count": int(len(vintage_only_df)),
            "vintage_only_start": (
                vintage_only_df["observation_date"].iloc[0].strftime("%Y-%m-%d")
                if not vintage_only_df.empty
                else None
            ),
            "vintage_only_end": (
                vintage_only_df["observation_date"].iloc[-1].strftime("%Y-%m-%d")
                if not vintage_only_df.empty
                else None
            ),
        },
        "rebasing": {
            "rebasing_likely": rebasing_likely,
            "median_level_ratio": _clean_float(median_ratio),
            "mean_level_ratio": mean_ratio,
            "min_level_ratio": min_ratio,
            "max_level_ratio": max_ratio,
            "level_ratio_cv": (std_ratio / mean_ratio) if mean_ratio else None,
            "estimated_rebasing_shift_pct": (
                (float(median_ratio) - 1.0) * 100.0 if np.isfinite(median_ratio) else None
            ),
        },
        "level_metrics": {
            "raw_mean_diff": _clean_float(raw_level_diffs.mean())
            if not raw_level_diffs.empty
            else None,
            "raw_max_abs_diff": _clean_float(raw_level_diffs.abs().max())
            if not raw_level_diffs.empty
            else None,
            "raw_mean_pct_diff": _clean_float(matched_df["level_pct_diff"].mean())
            if not matched_df.empty
            else None,
            "rebased_mae_pct": _clean_float(rebased_pct_diffs.abs().mean())
            if not rebased_pct_diffs.empty
            else None,
            "rebased_max_abs_pct": _clean_float(rebased_pct_diffs.abs().max())
            if not rebased_pct_diffs.empty
            else None,
        },
        "growth_metrics": {
            "qoq": _summarize_revision_metric(
                matched_df,
                "vintage_qoq_pct",
                "latest_qoq_pct",
                "qoq_revision_pp",
                thresholds=(0.1, 0.25, 0.5),
            ),
            "qoq_saar": _summarize_revision_metric(
                matched_df,
                "vintage_qoq_saar_pct",
                "latest_qoq_saar_pct",
                "qoq_saar_revision_pp",
                thresholds=(0.1, 0.5, 1.0),
            ),
            "yoy": _summarize_revision_metric(
                matched_df,
                "vintage_yoy_pct",
                "latest_yoy_pct",
                "yoy_revision_pp",
                thresholds=(0.1, 0.5, 1.0),
            ),
        },
        "decade_breakdown": _build_decade_breakdown(matched_df),
        "top_revisions": _build_top_revisions(matched_df, top_n=top_n),
    }

    return ComparisonResult(
        vintage_meta=vintage.metadata,
        latest_meta=latest.metadata,
        aligned=aligned,
        summary=_clean_json_value(summary),
    )


def compare_files(
    vintage_path: Path | str = _DEFAULT_VINTAGE_PATH,
    latest_path: Path | str = _DEFAULT_LATEST_PATH,
    top_n: int = 15,
    periods_per_year: int | None = None,
) -> ComparisonResult:
    """Load a vintage dataset and a latest dataset from disk and compare them."""
    vintage = load_series(vintage_path)
    latest = load_series(latest_path)
    return compare_series(vintage, latest, top_n=top_n, periods_per_year=periods_per_year)


def _fmt_num(val: float | None, decimals: int = 3, signed: bool = False) -> str:
    if val is None:
        return "N/A"
    fmt = f"{{:{'+' if signed else ''},.{decimals}f}}"
    return fmt.format(val)


def render_markdown_report(result: ComparisonResult) -> str:
    """Format ComparisonResult into a clear Markdown summary report."""
    s = result.summary
    v_meta = s["vintage"]
    l_meta = s["latest"]
    cov = s["coverage"]
    reb = s["rebasing"]
    saar = s["growth_metrics"]["qoq_saar"]
    yoy = s["growth_metrics"]["yoy"]

    lines: list[str] = [
        f"# RevisionRadar Report: {v_meta['series_id']}",
        "",
        "## 1. Datasets & Coverage",
        "",
        "| Attribute | Archival Vintage | Latest Release |",
        "| :--- | :--- | :--- |",
        f"| Source file | `{Path(v_meta['source_path']).name}` | `{Path(l_meta['source_path']).name}` |",
        f"| Vintage date | {v_meta.get('vintage_date') or 'N/A'} | {l_meta.get('vintage_date') or 'Current'} |",
        f"| Units | {v_meta.get('units') or 'Unspecified'} | {l_meta.get('units') or 'Unspecified (see rebasing note)'} |",
        f"| Observations | {v_meta['row_count']} | {l_meta['row_count']} |",
        f"| Date range | {v_meta['start_date']} to {v_meta['end_date']} | {l_meta['start_date']} to {l_meta['end_date']} |",
        "",
        f"- **Overlapping observations:** {cov['matched_count']} "
        f"({cov['matched_start']} to {cov['matched_end']})",
        f"- **New observations in latest only:** {cov['latest_only_count']} "
        f"({cov['latest_only_start']} to {cov['latest_only_end']})"
        if cov["latest_only_count"]
        else "- **New observations in latest only:** 0",
        f"- **Observations only in vintage:** {cov['vintage_only_count']}",
        "",
        "## 2. Base-Year Rebasing vs. Real Growth Revisions",
        "",
    ]

    if reb["rebasing_likely"]:
        lines.append(
            f"> **Rebasing detected:** The median level ratio (`latest / vintage`) across "
            f"overlapping quarters is **{reb['median_level_ratio']:.4f}** "
            f"(**{_fmt_num(reb['estimated_rebasing_shift_pct'], 2, signed=True)}%**, "
            f"range `{reb['min_level_ratio']:.4f}` to `{reb['max_level_ratio']:.4f}`). "
            f"This reflects BEA's chained-dollar base-year shift (e.g., 2012 dollars to 2017 dollars). "
            f"Because proportional rescaling cancels out in quarter-over-quarter and year-over-year "
            f"growth rates, growth-rate revisions isolate genuine data and methodology updates."
        )
    else:
        lines.append(
            f"- Median level ratio (`latest / vintage`): `{_fmt_num(reb['median_level_ratio'], 4)}`"
        )

    lines.extend(
        [
            "",
            "### Growth-Rate Revision Summary",
            "",
            "| Metric | QoQ Annualized (SAAR) | Year-over-Year (YoY) |",
            "| :--- | ---: | ---: |",
            f"| Valid comparison quarters | {saar['count']} | {yoy['count']} |",
            f"| Mean revision (bias, pp) | {_fmt_num(saar['mean_revision_pp'], 4, signed=True)} | {_fmt_num(yoy['mean_revision_pp'], 4, signed=True)} |",
            f"| Mean absolute revision (MAE, pp) | {_fmt_num(saar['mae_pp'], 4)} | {_fmt_num(yoy['mae_pp'], 4)} |",
            f"| Root mean squared revision (RMSE, pp) | {_fmt_num(saar['rmse_pp'], 4)} | {_fmt_num(yoy['rmse_pp'], 4)} |",
            f"| Max absolute revision (pp) | {_fmt_num(saar['max_abs_revision_pp'], 4)} | {_fmt_num(yoy['max_abs_revision_pp'], 4)} |",
            f"| Sign flips (growth direction reversed) | {saar['sign_flips']} | {yoy['sign_flips']} |",
            f"| Revisions > 0.10 pp | {saar['threshold_counts']['gt_0_1pp']} | {yoy['threshold_counts']['gt_0_1pp']} |",
            f"| Revisions > 0.50 pp | {saar['threshold_counts']['gt_0_5pp']} | {yoy['threshold_counts']['gt_0_5pp']} |",
            f"| Revisions > 1.00 pp | {saar['threshold_counts']['gt_1_0pp']} | {yoy['threshold_counts']['gt_1_0pp']} |",
            "",
        ]
    )

    if s["decade_breakdown"]:
        lines.extend(
            [
                "## 3. Revisions by Decade",
                "",
                "| Decade | Quarters | Mean Level Ratio | Rebased Level MAE (%) | QoQ SAAR Bias (pp) | QoQ SAAR MAE (pp) | Max Abs QoQ SAAR (pp) |",
                "| :--- | ---: | ---: | ---: | ---: | ---: | ---: |",
            ]
        )
        for dec in s["decade_breakdown"]:
            lines.append(
                f"| {dec['decade']} | {dec['matched_quarters']} | "
                f"{_fmt_num(dec['mean_level_ratio'], 4)} | "
                f"{_fmt_num(dec['rebased_level_mae_pct'], 3)} | "
                f"{_fmt_num(dec['qoq_saar_mean_bias_pp'], 3, signed=True)} | "
                f"{_fmt_num(dec['qoq_saar_mae_pp'], 3)} | "
                f"{_fmt_num(dec['qoq_saar_max_abs_pp'], 3)} |"
            )
        lines.append("")

    if s["top_revisions"]:
        lines.extend(
            [
                f"## 4. Top {len(s['top_revisions'])} Largest QoQ Annualized Revisions",
                "",
                "| Date | Vintage SAAR (%) | Latest SAAR (%) | Revision (pp) | Revision (bps) | YoY Revision (pp) | Level Ratio |",
                "| :--- | ---: | ---: | ---: | ---: | ---: | ---: |",
            ]
        )
        for rec in s["top_revisions"]:
            lines.append(
                f"| {rec['observation_date']} | "
                f"{_fmt_num(rec['vintage_qoq_saar_pct'], 2)} | "
                f"{_fmt_num(rec['latest_qoq_saar_pct'], 2)} | "
                f"{_fmt_num(rec['qoq_saar_revision_pp'], 2, signed=True)} | "
                f"{_fmt_num(rec['qoq_saar_revision_bps'], 0, signed=True)} | "
                f"{_fmt_num(rec['yoy_revision_pp'], 2, signed=True)} | "
                f"{_fmt_num(rec['level_ratio'], 4)} |"
            )
        lines.append("")

    return "\n".join(lines)


def plot_revision_overview(result: ComparisonResult, output_path: Path | str) -> Path:
    """Generate a 4-panel diagnostic chart summarizing level shifts and growth revisions."""
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    matched = result.matched
    dest = Path(output_path)
    dest.parent.mkdir(parents=True, exist_ok=True)

    fig, axes = plt.subplots(2, 2, figsize=(14, 9), constrained_layout=True)
    fig.suptitle(
        f"RevisionRadar: {result.vintage_meta.series_id} "
        f"({result.vintage_meta.vintage_date or 'Vintage'} vs Latest)",
        fontsize=14,
        fontweight="bold",
    )

    # Panel 1: Level ratio showing base-year rebasing + divergence
    ax1 = axes[0, 0]
    if not matched.empty:
        ax1.plot(matched["observation_date"], matched["level_ratio"], color="#1f77b4", lw=1.6)
        med = result.summary["rebasing"]["median_level_ratio"]
        if med is not None:
            ax1.axhline(med, color="#d62728", ls="--", lw=1.1, label=f"Median ratio = {med:.4f}")
            ax1.legend(loc="upper left", frameon=True)
    ax1.set_title("Level Ratio (Latest / Vintage) Across Overlapping Quarters")
    ax1.set_ylabel("Ratio")
    ax1.grid(alpha=0.25)

    # Panel 2: QoQ SAAR revision time series
    ax2 = axes[0, 1]
    saar_valid = matched.dropna(subset=["qoq_saar_revision_pp"])
    if not saar_valid.empty:
        colors = np.where(saar_valid["qoq_saar_revision_pp"] >= 0, "#2ca02c", "#d62728")
        ax2.bar(
            saar_valid["observation_date"],
            saar_valid["qoq_saar_revision_pp"],
            width=75,
            color=colors,
            alpha=0.85,
        )
        ax2.axhline(0.0, color="#333333", lw=0.8)
    ax2.set_title("QoQ Annualized Growth Revisions (Latest - Vintage)")
    ax2.set_ylabel("Percentage Points (pp)")
    ax2.grid(alpha=0.25)

    # Panel 3: Recent window QoQ SAAR comparison (last 20 matched quarters)
    ax3 = axes[1, 0]
    recent = saar_valid.tail(20)
    if not recent.empty:
        ax3.plot(
            recent["observation_date"],
            recent["vintage_qoq_saar_pct"],
            marker="o",
            ms=4,
            lw=1.5,
            label=f"Vintage ({result.vintage_meta.vintage_date or 'archive'})",
            color="#ff7f0e",
        )
        ax3.plot(
            recent["observation_date"],
            recent["latest_qoq_saar_pct"],
            marker="s",
            ms=4,
            lw=1.5,
            label="Latest",
            color="#1f77b4",
        )
        ax3.axhline(0.0, color="#333333", lw=0.7, ls=":")
        ax3.legend(loc="best", frameon=True)
    ax3.set_title("Recent Overlap: QoQ SAAR Growth (%)")
    ax3.set_ylabel("Annualized %")
    ax3.grid(alpha=0.25)

    # Panel 4: Decade MAE bar chart
    ax4 = axes[1, 1]
    decades = result.summary.get("decade_breakdown", [])
    if decades:
        labels = [d["decade"] for d in decades]
        maes = [d["qoq_saar_mae_pp"] or 0.0 for d in decades]
        ax4.bar(labels, maes, color="#4c78a8", alpha=0.9)
        ax4.margins(y=0.15)
        for idx, val in enumerate(maes):
            ax4.text(idx, val, f"{val:.3f}", ha="center", va="bottom", fontsize=8)
    ax4.set_title("Mean Absolute QoQ SAAR Revision by Decade")
    ax4.set_ylabel("MAE (pp)")
    ax4.grid(axis="y", alpha=0.25)

    fig.savefig(dest, dpi=150)
    plt.close(fig)
    return dest


def write_reports(
    result: ComparisonResult,
    output_dir: Path | str = _DEFAULT_REPORTS_DIR,
    generate_plots: bool = True,
) -> dict[str, Path]:
    """Write CSV comparison table, JSON summary, Markdown report, and optional overview plot."""
    out = Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)

    csv_path = out / "revision_comparison.csv"
    export_df = result.aligned.copy()
    export_df["observation_date"] = export_df["observation_date"].dt.strftime("%Y-%m-%d")
    export_df.to_csv(csv_path, index=False)

    json_path = out / "revision_summary.json"
    json_path.write_text(json.dumps(result.summary, indent=2), encoding="utf-8")

    md_path = out / "revision_report.md"
    md_path.write_text(render_markdown_report(result), encoding="utf-8")

    written: dict[str, Path] = {
        "csv": csv_path,
        "json": json_path,
        "markdown": md_path,
    }
    if generate_plots:
        plot_path = out / "revision_overview.png"
        plot_revision_overview(result, plot_path)
        written["plot"] = plot_path

    return written


def build_arg_parser() -> argparse.ArgumentParser:
    """Create CLI argument parser for RevisionRadar."""
    parser = argparse.ArgumentParser(
        description="Compare an archival macroeconomic vintage against a latest release."
    )
    parser.add_argument(
        "--vintage",
        type=Path,
        default=_DEFAULT_VINTAGE_PATH,
        help="Path to archival vintage dataset (.xlsx or .csv).",
    )
    parser.add_argument(
        "--latest",
        type=Path,
        default=_DEFAULT_LATEST_PATH,
        help="Path to latest release dataset (.csv or .xlsx).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=_DEFAULT_REPORTS_DIR,
        help="Directory where comparison reports will be written.",
    )
    parser.add_argument(
        "--top-n",
        type=int,
        default=15,
        help="Number of largest growth-rate revisions to highlight.",
    )
    parser.add_argument(
        "--no-plots",
        action="store_true",
        help="Skip generating PNG visualization charts.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    """CLI entry point for generating vintage revision reports."""
    args = build_arg_parser().parse_args(argv)
    result = compare_files(
        vintage_path=args.vintage,
        latest_path=args.latest,
        top_n=args.top_n,
    )
    written = write_reports(
        result,
        output_dir=args.output_dir,
        generate_plots=not args.no_plots,
    )

    cov = result.summary["coverage"]
    saar = result.summary["growth_metrics"]["qoq_saar"]
    print(
        f"Compared {result.vintage_meta.label} vs {result.latest_meta.label}: "
        f"{cov['matched_count']} matched quarters, {cov['latest_only_count']} new quarters."
    )
    print(
        f"QoQ SAAR MAE: {_fmt_num(saar['mae_pp'], 4)} pp | "
        f"Max abs revision: {_fmt_num(saar['max_abs_revision_pp'], 4)} pp"
    )
    for kind, path in written.items():
        print(f"Wrote {kind}: {path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
