# RevisionRadar

RevisionRadar compares archival macroeconomic data vintages (ALFRED Excel workbooks) against current releases (FRED CSV exports) to separate **base-year rebasing shifts** from **true growth-rate and level revisions**.

## Project Structure

```text
RevisionRadar/
├── data/
│   └── raw/
│       ├── GDPC1.csv
│       └── GDPC1_2.xlsx
├── src/
│   └── revisionradar/
│       ├── __init__.py
│       └── compare.py
├── tests/
│   └── test_compare.py
├── reports/
├── requirements.txt
└── README.md
```

## Datasets

- **`data/raw/GDPC1_2.xlsx`**: ALFRED archival vintage (`2020-01-30`) of US Real Gross Domestic Product (`GDPC1`), quarterly SAAR in **Billions of Chained 2012 Dollars** (`1947-01-01` to `2019-10-01`, 292 observations).
- **`data/raw/GDPC1.csv`**: Latest FRED release of `GDPC1` (`1947-01-01` to `2026-07-01`, 319 observations), denominated in **Billions of Chained 2017 Dollars** following BEA's 2023 comprehensive NIPA revision.

## Setup

```powershell
cd E:\RevisionRadar
python -m pip install -r requirements.txt
```

## Usage

Run the comparison pipeline directly to regenerate outputs in `reports/`:

```powershell
python src/revisionradar/compare.py
```

Or run as a module with explicit paths and options:

```powershell
$env:PYTHONPATH = "src"
python -m revisionradar.compare `
  --vintage data/raw/GDPC1_2.xlsx `
  --latest data/raw/GDPC1.csv `
  --output-dir reports `
  --top-n 15
```

Pass `--no-plots` to skip PNG chart generation.

### Generated Outputs (`reports/`)

- `revision_comparison.csv`: Aligned quarter-by-quarter table with raw levels, level ratios, median-rebased levels, QoQ %, QoQ annualized (SAAR) %, YoY %, and revision columns.
- `revision_summary.json`: Machine-readable coverage stats, rebasing diagnostics, error metrics (bias, MAE, RMSE, correlation, sign flips), decade breakdown, and top revisions.
- `revision_report.md`: Executive Markdown report summarizing key findings.
- `revision_overview.png`: 4-panel diagnostic chart (level ratio, QoQ SAAR revisions over time, recent overlap growth path, and decade MAE).

## Running Tests

```powershell
cd E:\RevisionRadar
python -m pytest -v
```
