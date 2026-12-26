# Product Requirements

> Owns: Product problem, users, scope, prioritized requirements, non-functional constraints, and open product questions. Update when: scope, goals, non-goals, or requirements change.

## Status

- Stage: `Active`

## Problem & Users

- **Problem:** Real-world business spreadsheets (ERP exports, accounting reports, operations logs, partner uploads) rarely start at cell `A1` with clean types. They contain title preambles, merged multi-row headers, hidden rows/columns, stacked multi-table tabs, trailing footers, inconsistent locale number/date formatting, broken OOXML packaging metadata, and mixed-type columns that break `pandas.read_excel()` or PyArrow/BigQuery ingestion.
- **Users:** Python data engineers, backend upload pipelines, analytics teams, and downstream ingestion services converting untrusted or messy spreadsheets into clean tabular `pandas.DataFrame` / PyArrow / BigQuery outputs.

## Scope & Non-Goals

- **In scope (current release / MVP):**
  - Offline Python library parsing `.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv`, `.txt`, and binary streams (`BytesIO`, `BufferedReader`, `SpooledTemporaryFile`, non-seekable streams) into clean `pandas.DataFrame` objects.
  - Automatic structure, header, pivot, locale, hidden-dimension, merged-cell, footer, and multi-table detection with full manual override via `SheetConfig` and `MultiSheetOptions`.
  - Safe in-memory recovery from common non-data OOXML metadata defects (missing/corrupt `[Content_Types].xml`, broken `<sheetView>`/`<pageSetup>`, duplicate benign attributes) without modifying inputs.
  - Type-safe normalization (whitespace, missing markers, locale-aware numbers, dates, leading-zero identifier preservation, BigQuery/PyArrow column sanitization and flat-schema coercion).
  - Multi-sheet orchestration (`analyze_excel`, `read_all_sheets`, `MultiSheetParser.open_views`) and optional single-cell formula evaluation fallback (`messy-xlsx[formulas]`) for `MessyWorkbook.get_cell()`.
- **Deferred (out of scope for now):**
  - `.xlsb` binary workbook parsing (currently detected as `FormatType.XLSB` without a dedicated reader).
  - Native Polars / DuckDB output adapters (callers convert via zero-copy PyArrow from normalized DataFrames).
- **Non-goals:**
  - Creating, modifying, formatting, or writing spreadsheet files back to disk.
  - Full-workbook Excel recalculation engine for DataFrame reads (DataFrames intentionally read Excel's saved cached values or formula strings via `evaluate_formulas`).
  - Network, cloud-storage (S3/GCS/HTTP), or database I/O connectors (callers supply local paths or binary streams).
  - GUI tools, interactive spreadsheet viewers, or standalone CLI ETL runners.

## Goals & Success Metrics

- **Data fidelity:** Zero silent numeric/date corruption, zero `pd.NA` row-filter data loss, and 100% PyArrow/BigQuery flat-table validation on normalized outputs.
- **API stability:** 100% backward compatibility on all exported symbols, signatures, positional prefixes, defaults, and enums (`tests/test_api_compatibility.py`).
- **Untrusted input safety:** Zero unhandled exceptions, zero XXE/DTD execution, zero ReDoS, bounded memory/decompression caps, and zero FD/temp-file/cursor leaks across malformed or adversarial inputs.
- **Verification quality:** Full test suite, contract gate, core-only install (no optional extras), strict `mypy`, `ruff`, `bandit`, `pip-audit`, `mkdocs --strict`, and harness check passing green.

## Requirements

`P0` = Must-have, `P1` = Should-have, `P2` = Later.

| ID | Priority | Requirement | Acceptance Signal |
| --- | --- | --- | --- |
| `REQ-01` | `P0` | Parse messy XLSX/XLSM/XLS/CSV/TSV files and binary streams without closing caller streams or mutating configs/files | `tests/test_source_handle.py`, `tests/test_resource_lifecycle.py`, `tests/test_parse_plan.py` |
| `REQ-02` | `P0` | Safely bound untrusted OOXML parsing (universal DTD rejection, counting-stream byte cap, linear XML repair, grid-materialization safety cap) | `tests/test_parsing/test_ooxml_validation.py`, `tests/test_parsing/test_manifest_recovery.py`, adversarial security tests |
| `REQ-03` | `P0` | Accurate locale-aware numeric, date, missing-value, and PyArrow/BigQuery normalization with zero silent corruption | `tests/test_normalization/`, `tests/test_bigquery_compatibility.py`, Hypothesis properties |
| `REQ-04` | `P0` | Multi-sheet analysis, filtering, single-pass `open_views()`, and multi-table extraction (`read_excel_tables`) | `tests/test_parsing/test_sheet_views.py`, `tests/test_parsing/test_multi_sheet_contracts.py`, `tests/test_parsing/test_range_projection.py` |
| `REQ-05` | `P1` | Working optional `messy-xlsx[formulas]` single-cell evaluation against real `formulas>=1.3` with external links disabled and stream support | Real unmocked integration tests in `tests/test_formulas/` |
| `REQ-06` | `P1` | Future-proof `.xls` fallback (direct `xlrd` without deprecated pandas `engine="xlrd"`) and accurate PEP 561 public type annotations | `tests/test_parsing/test_xls_handler.py`, zero `Pandas4Warning`, downstream `mypy` check |

## Non-Functional Requirements

- **Performance & scale:** Bounded-memory batched streaming on tall XLSX sheets (`tests/test_parsing/test_xlsx_batches.py`), single-archive/single-decode reuse in `open_views()` (`tests/test_parsing/test_sheet_views.py`), and wide-frame deduplication (`tests/test_normalization/test_wide_frames.py`).
- **Security & privacy:** Strictly offline (zero outbound network calls), untrusted-input safe (DTD/XXE, ReDoS, ZIP bomb, path-traversal, and OOM defenses), and 100% synthetic PII-free test fixtures (`tests/test_fixture_hygiene.py`).
- **Reliability & durability:** Stateless library; all expected failures raise typed `MessyXlsxError` subclasses with structured `.to_dict()` payloads and intact caller streams.
- **Platform & compatibility:** Python `>=3.11`, `pandas>=3.0`, `pyarrow>=23.0`, cross-platform Linux/macOS/Windows; core package operates without optional `[formulas]` or `[xls]` extras.
- **Cost & usage limits:** N/A — local offline library with no hosted infrastructure or third-party API calls.

## Open Questions

- *(None currently blocking.)*
