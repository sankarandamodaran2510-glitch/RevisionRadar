"""RevisionRadar: Macroeconomic data vintage comparison and revision diagnostics."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from .compare import (
        ComparisonResult,
        LoadedSeries,
        SeriesMetadata,
        compare_files,
        compare_series,
        load_csv_series,
        load_excel_series,
        load_series,
        write_reports,
    )

__all__ = [
    "ComparisonResult",
    "LoadedSeries",
    "SeriesMetadata",
    "compare_files",
    "compare_series",
    "load_csv_series",
    "load_excel_series",
    "load_series",
    "write_reports",
]


def __getattr__(name: str) -> Any:
    if name in __all__:
        from . import compare

        return getattr(compare, name)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
