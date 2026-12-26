# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.13.1] - 2026-12-26

### Security

- Reject XML document type declarations (`DOCTYPE` / entity declarations) across
  all OOXML streaming and recovery parsers (`defusedxml` and Expat handlers).
- Enforce counting-stream decompressed byte caps (`8 MiB` for metadata parts)
  against spoofed ZIP headers, linear-time malformed XML tag repair (preventing
  regex backtracking DoS), and a `25,000,000`-cell grid materialization cap
  checked before Calamine or openpyxl sheet loading.
- Block external workbook link loading in optional formula evaluation
  (`keep_links=False`) and bind unresolved external references to `#REF!`.

### Changed

- Read legacy `.xls` fallback workbooks directly via `xlrd.open_workbook()`
  instead of deprecated `pandas.ExcelFile(..., engine="xlrd")`, eliminating
  pandas 4 deprecation warnings while preserving cell-type parity.
- Widen public PEP 561 type annotations (`SourceInput`, `PathInput`, and
  `MessyWorkbook.to_dataframes()` overloads) so strict downstream `mypy`
  consumers can pass `Path`, `os.PathLike`, and `BytesIO` without casts.
- Tighten packaging metadata (`license-files = ["LICENSE"]`, `mkdocs>=1.6,<2`)
  and remove obsolete `xlcalculator` references.

### Fixed

- **Numeric and locale normalization:** Stop corrupting 3+-decimal floats and
  dotted/multi-group tokens (such as IP addresses, semver strings, and dotted
  dates), strip currency/accounting wrappers before locale voting, and preserve
  `Decimal` values safely.
- **Date normalization and inference:** Respect snake_case and camelCase date
  tokens (fixing named date/datetime columns while protecting non-date columns
  such as `days_outstanding`, `birth_year`, and `lead_time`), guard partial
  month-year and time-only strings against fabricating year `0001` or today's
  date, and raise the unhinted Excel serial date floor to `18264` while keeping
  `1` when explicit `DATE`/`TIMESTAMP` hints are supplied.
- **Pandas 3 `pd.NA`, `ArrowDtype`, and PyArrow coercion:** Make `drop_regex`
  and `drop_conditions` NA-safe without integer-to-float upcasting, handle mixed
  `datetime`/`date`, tz-aware/naive, out-of-range integers, `uint64`, high-scale
  `Decimal`, `complex`, `Categorical`, `SparseDtype`, and `ArrowDtype` columns
  without crashing or silently losing values.
- **Format detection, structure, and lifecycle:** Detect CFB-encrypted Excel
  uploads reliably, guard HTML/XML-as-XLS streams and UTF-16 BOM delimited
  files, fix omitted `<row r>` attributes, empty-string `StructureAnalyzer`
  inputs, Strict OOXML / chartsheet handling, `MultiSheetOptions(sheets=[])`,
  source-scoped `share_workbook()`, post-close `MessyWorkbook` guards, and
  `UnsupportedFunctionError` pickling.
- **Optional `[formulas]` engine:** Restore real `formulas>=1.3.4` evaluation
  for both file paths and `BytesIO` streams, unwrap `XlError`/empty/`Ranges`
  results cleanly, isolate per-cell compilation errors, handle `ArrayFormula` /
  `DataTableFormula` cells, and delegate circular-reference detection properly.

## [0.13.0] - 2026-12-16

### Added

- Accept sanitized column names in `type_hints` and support hints in
  `MultiSheetOptions` and `read_all_sheets()`. Literal headers take precedence.

### Changed

- Keep leading zeros in Excel text identifiers. To keep the previous numeric
  conversion, use a hint such as `type_hints={"order_id": "INTEGER"}`. For CSV
  and TSV, use `type_hints={"order_id": "TEXT"}` to preserve leading zeros.
- Speed up conversion of large columns of integer text and processing of
  repeated columns in wide worksheets.

### Fixed

- Allow decimal conventions to vary by column in automatically detected
  worksheets and tables. Respect explicit locales and separators.
- Keep numeric fields such as `Paid`, `Batch Size`, and `Tracking Cost` out of
  identifier inference.
- Resolve hints against the remaining headers after empty columns drop.
  Preserve the original meaning of duplicate headers during date conversion.
- Detect the delimiter after long skipped preambles in CSV and TSV files.

## [0.12.0] - 2026-12-15

### Added

- Added `MultiSheetParser.open_views()` and `SheetViews` for reading sheet
  metadata, normalized data, data without number conversion and raw cells
  together. The context manager closes the workbook on early exit.
- Added benchmarks for combined views, explicit ranges and detected tables.

### Changed

- Reuse workbook and worksheet data within one read. Small, explicit XLSX
  ranges can skip constructing unrelated cells. Eligible tables share a
  single ordered traversal of the worksheet.

### Fixed

- Recover a missing or unreadable XLSX content-types manifest in memory
  when the package links identify all required parts. The original workbook
  remains unchanged.
- Handle duplicate sheet visibility attributes during preview and table
  reads, and close the archive if loading fails.
- Preserve XML date and time semantics in optimized table reads, including
  extreme serials and fractional seconds near rounding boundaries.
- Report malformed cell coordinates outside a requested range and reject
  non-finite numeric cells in table reads.

## [0.11.0] - 2026-12-15

### Added

- Added `formula_cache_counts()` for per-sheet counts of physical rows with
  saved or missing formula results. The scan never evaluates a formula.
- Added `MultiSheetParser.read_raw_sheet()` for upload previews. Pass the
  zero-based `SheetInfo.header_row` and the label count `SheetInfo.header_rows`
  to preserve the first record in a headerless list. Restored the 0.9
  `MultiSheetParser._handler.parse()` call used by existing clients.
- Added independent `normalize_dates` and `normalize_whitespace` switches to
  `read_all_sheets()`. Both default to enabled, preserving 0.10 behavior.
- Added `make test-contracts` for quick checks of public APIs, generated inputs,
  and the upload preview and normalization calls used by existing clients.
- Added an optional `--max-peak-mib` limit to the parsing benchmark.

### Changed

- Bulk reads raise on a selected sheet with a parsing error. Analysis keeps
  reporting sheet errors in `skip_reason`. Use
  `MessyWorkbook.to_dataframes(include_errors=True)` for partial results.
- Bulk reads now include one-column data sheets. Pass `min_cols=2` for
  the previous threshold. Sheets with headers alone are marked as empty.
- Accept consistent delimited exports with an Excel suffix.
- Replaced `fastexcel` with `python-calamine>=0.10.0` for cached workbook values.
  Excel booleans and floating-point cells can now retain their native values
  where the previous reader returned text or rounded numbers.
- Filtered sheet names before analysis, eliminated the second DataFrame used for
  selection, and reused the decoded worksheet for the subsequent data read.
  Analysis keeps bounded header and footer samples. Range reads, hidden-cell
  filtering and formula expressions use a streaming reader.
- Tall rectangular XLSX reads convert rows in batches, preserving column
  inference when a later batch introduces a different value type.
- Reduced full-column copies during normalization and deferred formula-engine
  initialization until individual cell evaluation requires it.
- Read CSV data from the original source in buffered chunks. Legacy XLS files now
  use Calamine by default, with `xlrd` available as an optional fallback.

### Fixed

- Preserved numeric first records in unlabelled lists and visible records
  following hidden labels.
- Preserved blank records, leading zeros, literal text and duplicate column
  labels in raw previews of delimited exports with Excel file extensions.
- Used workbook signatures to select the reader when XLS and XLSX extensions
  are swapped.
- Checked worksheet XML beyond the sampled rows. Conflicting attributes
  raise typed errors. Recoverable duplicate attributes keep row order.
- Read workbook metadata with `defusedxml` and reject document type
  declarations in the workbook part.
- Recovered readable cells from workbooks with damaged display metadata or
  a broken package manifest. Preserved hidden dimensions on cached reads.
- Kept inferred table boundaries stable across trailing styles and merges.
  Recovered records from empty first sections and ambiguous final labels.
- Preserved non-date text appearing late in a date-like column. Repeated table
  headings and section titles that used to become null may now remain in the
  output. Preserved large integer values and fixed locale inference across columns.
- Protected duplicate header suffixes and invalidated cached metadata after a
  workbook is replaced.
- Kept detail sheets in bulk results when they contain a total row or mention
  pivot terminology in ordinary data cells.
- Preserved padded CSV identifiers when text hints are supplied or numeric
  normalization is disabled. Improved detection of banners, quoted fields,
  decimal commas, UTF-16 streams and Windows-1252 text.
- Applied each table's own header and row offsets when a sheet has several
  sections. Explicit reads retain header information on filtered sheets.
- Fixed quoted worksheet references, hidden column groups, and raw reads of
  literal text that looks like an Excel error code.
- Kept exactly representable numbers numeric in mixed integer and float columns.
  Improved accounting negatives, currency and date handling with locale overrides.
- Applied custom column length limits to fallback labels and reserved words.
  Nonpositive limits now raise `ValueError`.

## [0.10.0] - 2026-07-21

### Changed

- Added `xlwt` to development dependencies so legacy `.xls` tests run instead of skip.
- Declared `pyarrow` as a runtime dependency because the `fastexcel` DataFrame conversion
  path requires it in clean installations.
- Reused the core `MessyWorkbook` pipeline for multi-sheet parsing, removing duplicate
  header detection, normalization, type coercion, and column cleaning code.
- Enabled the `fastexcel` path when structure analysis confirms that merged/hidden-cell
  handling is unnecessary.
- `SheetConfig.evaluate_formulas=False` now preserves formula expressions in DataFrames;
  the default reads cached results.
- Compiled sheet configuration, structure evidence, backend hints, and normalization
  choices into one private frozen parse plan before parsing.
- Centralized path, seekable-buffer, and read-once-stream access behind one internal source
  boundary shared by detection, analysis, validation, and format handlers.
- Reduced the source distribution to the package source and public project metadata instead
  of bundling test workbooks and internal development files.
- Gated PyPI publishing on strict tag/version validation, the complete reusable CI workflow,
  and the exact wheel and source distribution artifacts verified by that workflow.
- Made documentation builds and dependency vulnerability scans blocking CI checks and pinned
  release workflow actions to immutable commits.
- Preserved legacy custom detectors, handlers, and registry subclasses through fresh raw
  source borrows unless an extension explicitly opts into the internal handle contract.

### Fixed

- Exported `read_excel`, `read_excel_tables`, and `analyze_structure` through `__all__`.
- Added `SheetInfo.column_count` as a descriptive alias for `col_count`.
- Prevented `MessyTable.to_dataframe()` from mutating caller-owned configuration.
- Closed convenience-function workbooks and transient XLS/XLSX/CSV resources
  deterministically on both success and failure without closing caller-owned buffers.
- Made sheet structure access honor workbook header patterns and made table parsing inherit
  workbook configuration when no table-specific configuration is supplied.
- Prevented hidden rows outside the data region and sheet-global footer evidence from
  truncating detected table ranges.
- Restored caller-owned seekable streams to their exact entry position after success or
  failure, snapshotted non-seekable streams once, and retained caller ownership throughout.
- Normalized `bytearray` and `memoryview` streams only for backends that require true bytes,
  avoiding unconditional copies for ordinary seekable sources.
- Kept cached-value structure analysis separate from formula-expression detection so an
  uncached formula cannot change data bounds, header scoring, tables, or locale evidence.
- Limited CSV stream validation to the same bounded 1 KiB probe used for path inputs.
- Synchronized documented runtime dependencies with `pyproject.toml`.
- Corrected the property-test missing-value contract for `nil`/`NIL`.

## [0.9.0] - 2026-04-05

### Changed

- Raised minimum dependency versions to fastexcel 0.19.0, openpyxl 3.1.5, pandas 3.0.0,
  and NumPy 2.4.0.
- Updated optional formula/XLS and development dependency floors for the supported
  Python 3.11–3.14 matrix.
- Added 31 messy-workbook regression fixtures covering generated, malformed, and
  real-world-like inputs.

### Fixed

- Prevented numeric account codes and amounts from being misclassified as dates.
- Normalized mixed-locale numeric columns per value, preserving decimal values such as
  `0,22` as `0.22`.
- Preserved already-numeric values instead of re-parsing them through locale separators.
- Detected decimal separators without requiring thousands-separator evidence.
- Accounted for hidden rows when applying `skip_rows` during header detection.
- Restricted footer detection to specific footer phrases instead of matching bare `total`
  or `sum` text.
- Scanned across blank rows to detect separated footers.
- Constrained parsing of multi-table sheets to the detected primary table.
- Prevented the CSV fallback from decoding corrupted XLSX files as text.
- Improved multi-row header selection with an underscore-based tie-breaker.

## [0.8.0] - 2026-04-04

### Added

- **Enum types** for all configuration constants (`MergeStrategy`, `HeaderDetectionMode`,
  `HeaderFallback`, `DataType`, `FormatType`) with backward-compatible `StrEnum` base
  — raw strings like `"fill"` still work everywhere.
- **Input validation** on `SheetConfig` and `FormulaConfig` dataclasses via `__post_init__`:
  - `skip_rows`, `header_rows`, `skip_footer` must be >= 0
  - `header_confidence_threshold` must be 0.0–1.0
  - `FormulaConfig.max_iterations` and `max_depth` must be >= 1
- **PEP 561 `py.typed` marker** for downstream type-checker support.
- **CI workflow hardening**:
  - Separate lint, test, security, and build jobs.
  - Cross-platform matrix (Ubuntu, macOS, Windows) × Python 3.10–3.13.
  - Coverage gate: `--cov-fail-under=75`.
  - Security scanning via `bandit` + `pip-audit`.
- **Dependabot** configuration for automated dependency updates (pip + GitHub Actions).
- **Pre-commit hooks** (ruff check, ruff format, trailing-whitespace, check-yaml/toml).
- **Makefile** with `install`, `test`, `lint`, `format`, `typecheck`, `ci`, `benchmark`,
  `docs`, and `clean` targets.
- **Benchmark tests** using `pytest-benchmark` for regression tracking.
- **Documentation site** scaffolding with MkDocs Material + mkdocstrings.

### Changed

- **Expanded ruff rules**: added `SIM` (simplify), `RET` (return), `RUF` (ruff-specific),
  `C901` (McCabe complexity ≤ 10) to lint configuration.
- **Shared handler helpers**: extracted `is_fileobj()`, `reset_buffer()`, `get_file_desc()`,
  `read_file_content()` into `parsing/base_handler.py` — removed duplicates from
  `xlsx_handler.py`, `csv_handler.py`, `xls_handler.py`, and `handler_registry.py`.
- **Narrowed exception handling** across the codebase:
  - `workbook.py`: formula load/eval failures now catch specific types
    (`OSError`, `ValueError`, `TypeError`, `KeyError`) and emit `logger.debug()`.
  - `csv_handler.py`: metadata detection catches `ParserError`, `EmptyDataError`,
    `UnicodeDecodeError`, `ValueError`, `OSError` with debug logging.
  - `locale_detector.py`: cell access catches `AttributeError`, `IndexError`, `TypeError`.
  - `xlsx_handler.py`: fastexcel fallback catches `OSError`, `ValueError`, `RuntimeError`.
  - `_is_cell_merged` / `_is_cell_hidden`: narrowed to `AttributeError`, `TypeError`.
- **Replaced bare `assert`** in `get_cell()` with proper `FileError` raise.
- **Fixed `__version__`** from `"0.1.0"` to `"0.7.2"` (now `"0.8.0"`).

### Fixed

- Silent `except Exception: pass` blocks that swallowed errors without logging.
- Bare `assert self._wb is not None` that would raise `AssertionError` instead of
  a meaningful `FileError` when workbook was not loaded.
