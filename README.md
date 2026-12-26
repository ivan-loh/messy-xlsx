# messy-xlsx

[![Tests](https://github.com/ivan-loh/messy-xlsx/actions/workflows/test.yml/badge.svg)](https://github.com/ivan-loh/messy-xlsx/actions/workflows/test.yml)
[![PyPI version](https://badge.fury.io/py/messy-xlsx.svg)](https://badge.fury.io/py/messy-xlsx)

Parse messy spreadsheet files (XLSX, XLSM, XLS, CSV, and TSV) into clean pandas
DataFrames with intelligent structure detection, merged-cell handling, and type
normalization.

## Install

```bash
pip install messy-xlsx

# Optional: formula-evaluation fallback for individual cell access
pip install messy-xlsx[formulas]

# Optional fallback reader for legacy .xls files
pip install messy-xlsx[xls]

# Everything
pip install messy-xlsx[all]
```

## Quick Start

```python
from messy_xlsx import MessyWorkbook, read_excel

# Quick read
df = read_excel("data.xlsx")

# With options
df = read_excel("data.xlsx", sheet="Sheet1", skip_rows=2, normalize=False)

# Workbook API
with MessyWorkbook("data.xlsx") as wb:
    df = wb.to_dataframe(sheet="Sheet1")
    all_dfs = wb.to_dataframes()  # Every sheet that parses successfully
    structure = wb.get_structure(sheet="Sheet1")

# From bytes (S3, cloud storage)
import io
with MessyWorkbook(io.BytesIO(content), filename="data.xlsx") as wb:
    df = wb.to_dataframe()
```

`messy-xlsx` never closes a caller-owned binary stream. It reads seekable streams
from byte zero and restores their original cursor, including after a failure.
Non-seekable streams must be supplied before any bytes are consumed; they are
read once into an internal snapshot and remain open but exhausted. Use
`filename=` to provide a useful name when the stream has no `.name` attribute.

## Configuration

```python
from messy_xlsx import SheetConfig, MergeStrategy, HeaderDetectionMode

config = SheetConfig(
    # Row handling
    skip_rows=0,
    header_rows=1,
    skip_footer=0,
    cell_range=None,                       # "A1:F100"

    # Detection
    auto_detect=True,
    header_detection_mode="smart",         # or HeaderDetectionMode.SMART
    header_confidence_threshold=0.7,

    # Parsing
    merge_strategy="fill",                 # or MergeStrategy.FILL
    include_hidden=False,

    # Normalization
    normalize=True,
    normalize_dates=True,
    normalize_numbers=True,
    normalize_whitespace=True,
    sanitize_column_names=True,            # BigQuery-compatible names

    # DataFrame formula cells: saved cached values (True) or expressions (False)
    evaluate_formulas=True,
)

with MessyWorkbook("data.xlsx", sheet_config=config) as wb:
    df = wb.to_dataframe()
```

All string-based config values accept both raw strings and enum types:

```python
from messy_xlsx import MergeStrategy

# These are equivalent:
SheetConfig(merge_strategy="fill")
SheetConfig(merge_strategy=MergeStrategy.FILL)

# Enums compare equal to strings:
assert MergeStrategy.FILL == "fill"  # True
```

Invalid values raise `ValueError` at construction time:

```python
SheetConfig(skip_rows=-1)              # ValueError
SheetConfig(merge_strategy="banana")   # ValueError
```

## Multi-Sheet

```python
from messy_xlsx import MessyWorkbook, MultiSheetParser, analyze_excel, read_all_sheets

# Select likely data sheets, skipping empty and pivot-like sheets by default
results = read_all_sheets("data.xlsx")
for name, df in results.items():
    print(f"{name}: {len(df)} rows")

# Inspect the selection metadata used by read_all_sheets()
info = analyze_excel("data.xlsx")
for sheet in info:
    print(f"{sheet.name}: {sheet.row_count} rows, {sheet.column_count} cols")

# Compare the original cells and headers with the normalized data
parser = MultiSheetParser("data.xlsx")
for sheet in info:
    if sheet.name in results:
        raw = parser.read_raw_sheet(
            sheet.name, header_row=sheet.header_row, header_rows=sheet.header_rows
        )

# To attempt every sheet instead, use the workbook API
with MessyWorkbook("data.xlsx") as wb:
    all_sheets, errors = wb.to_dataframes(include_errors=True)
```

`read_all_sheets()` and `analyze_excel()` accept filesystem paths to XLSX,
XLSM, or XLS workbooks. For buffers, CSV/TSV files, or unfiltered all-sheet
parsing, use `MessyWorkbook`. A file with an Excel suffix can also be read
as delimited text when its sample contains multiple consistent records.

Bulk reads include one-column lists by default. Set `min_cols=2` to retain
the older width filter. Bulk reads include hidden values and keep multiple
sections together. For the first detected table with hidden rows and columns
excluded, use `read_excel()`. For separate tables, use `read_excel_tables()`.

To read a subset, pass `sheets=["Sales"]` to `read_all_sheets()`. Only selected
sheets undergo structure analysis. If a selected sheet fails to parse,
the read raises an error. Use `analyze_excel()` to inspect per-sheet skip
reasons or `to_dataframes(include_errors=True)` to keep successful frames
alongside the errors.

A numeric list without a label has `header_rows=0`. Pass both offsets shown
above to keep the first record in a raw preview. For delimited text exports,
raw previews keep blank records, padded numbers and literal text such as
`N/A`.

### Reading several views together

Use `open_views()` when an upload needs the raw cells and both cleaned
versions. It processes one sheet at a time and closes the workbook on exit.

```python
from messy_xlsx import MultiSheetParser

with MultiSheetParser("data.xlsx").open_views() as sheets:
    for views in sheets:
        if views.normalized is None:
            continue
        print(views.info.name, views.normalized.shape)
        print(views.raw.head(), views.numbers_off.head())
```

The three DataFrames can be edited independently. Holding on to every view
also keeps its data in memory. For a single cleaned result, use
`read_all_sheets()`.

For a small preview with known coordinates, use
`read_excel("data.xlsx", cell_range="B3:F23", auto_detect=False)`.
This treats the first row of the selection as labels. Automatic detection
still inspects the whole sheet for structure and locale.

When the XLSX content-types manifest is missing or unreadable, the reader
can use the workbook's internal links to recover the required metadata in
memory. Recovery leaves the file untouched and stops if the required links
are missing or ambiguous.

### Normalization options

Excel text IDs such as `"0007"` keep their leading zeros in columns like
`Order ID`, `SKU`, and `ZIP`. Numeric cells retain their stored values, even
when Excel displays extra zeros. Set a text hint for CSV, TSV, or a custom
header. Hints accept both the original header and its sanitized name.

```python
from messy_xlsx import read_all_sheets, read_excel

orders = read_excel("orders.csv", type_hints={"order_id": "TEXT"})
sheets = read_all_sheets("orders.xlsx", type_hints={"Order ID": "INTEGER"})
```

Set `normalize_numbers=False`,
`normalize_dates=False`, or `normalize_whitespace=False` to turn off individual
steps. See the [parsing benchmarks](https://github.com/ivan-loh/messy-xlsx/blob/main/benchmarks/README.md) for timings, peak
memory and reproduction steps.

## Output

Output is compatible with BigQuery/Arrow. Column names are sanitized by default
and mixed-type columns are coerced to strings.

## Dependencies

- Python >= 3.11
- defusedxml >= 0.7.1
- python-calamine >= 0.10.0
- openpyxl >= 3.1.5
- pandas >= 3.0
- numpy >= 2.4
- pyarrow >= 23.0

Optional:

- `formulas >= 1.3.4` (formula-evaluation fallback for `get_cell()`)
- `xlrd >= 2.0.2` (fallback for XLS files Calamine cannot open)

`SheetConfig.evaluate_formulas` does not recalculate a DataFrame: it chooses
between the workbook's saved formula results and formula expressions. See the
[documentation](https://ivan-loh.github.io/messy-xlsx/) for the full distinction.

## Development

```bash
# Install with dev dependencies
make install

# Check API contracts and upload compatibility during development
make test-contracts

# Run tests, lint, type check
make ci

# Run benchmarks
make benchmark

# Run starter-harness checks
make harness

# Serve documentation locally (requires: pip install -e ".[docs]")
make docs
```

See the [testing guide](https://github.com/ivan-loh/messy-xlsx/blob/main/tests/README.md) for generated cases, corpus checks
and instructions for reproducing a failure.

## Engineering & Governance Docs

- [AGENTS.md](https://github.com/ivan-loh/messy-xlsx/blob/main/AGENTS.md) — Canonical agent control plane, daily commands, and working rules
- [docs/INDEX.md](https://github.com/ivan-loh/messy-xlsx/blob/main/docs/INDEX.md) — Full catalog of architecture, development, testing, security, and risk docs
- [CONTRIBUTING.md](https://github.com/ivan-loh/messy-xlsx/blob/main/CONTRIBUTING.md) — PR workflow and review norms
- [SECURITY.md](https://github.com/ivan-loh/messy-xlsx/blob/main/SECURITY.md) — Vulnerability reporting policy

## License

MIT
