# Architecture

> Owns: Durable system shape that survives an implementation rewrite (boundaries, invariants, failure posture — keep transient details in source and `docs/plans/`). Update when: components, boundaries, invariants, or failure modes change.

## System Context

`messy-xlsx` is a stateless, offline Python library (`>=3.11`) that parses untrusted or real-world messy spreadsheet inputs (`.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv`, `.txt`, plus binary streams) into clean, PyArrow/BigQuery-compatible `pandas.DataFrame` objects. It makes zero outbound network calls and holds no external database state.

```text
Caller (Path / str / os.PathLike[str] / BinaryIO / IO[bytes])
  │
  ▼
Public Facade (`__init__.py`, `workbook.py`, `sheet.py`, `multi_sheet.py`)
  │
  ├──► Source & IO Boundary (`_source.py`, `_ooxml.py`, `_excel_reader.py`, `_worksheet.py`, `_window.py`)
  ├──► Detection & Caching (`detection/{format_detector,structure_analyzer,header_detector,locale_detector}.py`, `cache.py`)
  ├──► Pure Planning (`parsing/parse_plan.py`) ──► Handlers (`parsing/{xlsx,xls,csv}_handler.py`, `handler_registry.py`)
  ├──► Normalization Pipeline (`normalization/{pipeline,whitespace,missing_values,numbers,dates,type_coercion,type_inference}.py`)
  └──► Optional Cell Formula Engine (`formulas/{config,engine}.py` — single-cell `get_cell()` only)
```

## Codebase Map

| Module / Domain | Path(s) | Semantic Owner (What It Owns) | Allowed Dependencies |
| --- | --- | --- | --- |
| Public API & Facades | `src/messy_xlsx/{__init__,workbook,sheet,multi_sheet}.py` | User-facing workbook, sheet, table, multi-sheet, and `SheetViews` orchestration; PEP 561 public typing | All internal domains |
| Models, Enums & Exceptions | `src/messy_xlsx/{models,enums,exceptions,utils}.py` | Public dataclasses (`SheetConfig`, `StructureInfo`, `CellValue`), `StrEnum`s, `MessyXlsxError` hierarchy, cell/column helpers | Stdlib + pandas only |
| Source & OOXML Primitives | `src/messy_xlsx/{_source,_ooxml,_excel_reader,_worksheet,_window}.py` | Stream ownership/cursor restoration, DTD-forbidding & bounded OOXML XML/manifest repair, Strict OOXML & chartsheet support, source-scoped `ContextVar` workbook sharing, bounded window projection | Models, exceptions, utils, `defusedxml`, `openpyxl`, `python-calamine` |
| Detection & Cache | `src/messy_xlsx/detection/`, `src/messy_xlsx/cache.py` | Magic-byte & OLE2 `EncryptionInfo` format detection, OOXML/tabular structure analysis, header/pivot heuristics, locale detection, stat-keyed `StructureCache` | Models, exceptions, source/OOXML primitives |
| Parsing & Parse Plans | `src/messy_xlsx/parsing/` | Pure frozen `ParsePlan` compilation, `HandlerRegistry` dispatch, format handlers (`XLSXHandler`, `XLSHandler` with direct `xlrd` fallback, `CSVHandler`) | Models, exceptions, source/OOXML primitives |
| Normalization | `src/messy_xlsx/normalization/` | Whitespace, missing values, column-aware locale numbers, dates, semantic type inference, `ArrowDtype`-safe & PyArrow/BigQuery type coercion, wide-frame run deduplication | Models, utils, pandas, numpy, pyarrow |
| Optional Formula Engine | `src/messy_xlsx/formulas/` | Lazy optional `formulas>=1.3.4` backend for single-cell `get_cell()` evaluation on paths and binary streams, with external-link `#REF!` isolation (never DataFrame recalc) | Models, exceptions, utils, `_excel_reader`, `_source`, optional `formulas` |

## Dependency Rules & Parse-at-Boundary

- **Allowed direction:** `Public Facades -> Planning / Detection / Parsing / Normalization -> Source & OOXML Primitives -> Models / Enums / Exceptions / Utils`. Avoid circular imports between `detection/`, `parsing/`, and `normalization/`.
- **Pure planning boundary:** `parsing/parse_plan.py` compiles immutable `ParsePlan` objects from `(SheetConfig, StructureInfo, format_type)` without mutating caller configs or performing I/O.
- **Parse, don't validate:** Untrusted bytes/paths are wrapped once in `SourceHandle` (`_source.py`), format-sniffed via magic bytes and OLE2 directory inspection (`format_detector.py`), bounded before allocation (`_ooxml.py`), and decoded through typed models and `MessyXlsxError` subclasses at ingress.

## Invariants & Enforcement

| Invariant (Positive or Negative) | Scope / Boundary | Enforced By (Type / Lint / Test / Schema / Review) |
| --- | --- | --- |
| Caller-owned binary streams are never closed; seekable cursors are restored even on error | `_source.py`, all public readers | Contract tests (`tests/test_source_handle.py`, `tests/test_resource_lifecycle.py`) |
| Closed `MessyWorkbook` instances refuse reopened I/O while keeping cached metadata readable | `workbook.py` | Contract tests (`tests/test_edge_cases/test_slice4_contracts.py`) |
| Untrusted OOXML rejects DTDs/entities, caps XML repair reads at `8 MiB` (counting stream), repairs linearly, and caps rectangular grids at `25M` cells | `_ooxml.py`, `_excel_reader.py`, `_window.py`, `_worksheet.py`, `xlsx_handler.py`, `structure_analyzer.py` | Security tests (`tests/test_parsing/test_ooxml_security.py`) + [ADR 0001](adr/0001-untrusted-ooxml-resource-and-xml-limits.md) |
| Caller-owned `SheetConfig` and `MultiSheetOptions` are never mutated during parsing | `parse_plan.py`, `workbook.py`, `sheet.py` | Contract tests (`tests/test_parse_plan.py`, `tests/test_public_contracts.py`) |
| Public API exports, signatures, positional prefixes, defaults, enums, and PEP 561 types remain compatible | `src/messy_xlsx/__init__.py`, `workbook.py`, `multi_sheet.py`, `models.py`, `enums.py` | Contract tests (`tests/test_api_compatibility.py`, `tests/test_typing_contracts.py`) |
| OOXML metadata/manifest recovery never modifies input files on disk | `_ooxml.py`, `_excel_reader.py` | Contract tests (`tests/test_parsing/test_manifest_recovery.py`, `tests/test_parsing/test_workbook_recovery.py`) |
| Normalized DataFrames export cleanly to PyArrow/BigQuery with NA-safe row filters and sanitized unique column names | `normalization/pipeline.py`, `workbook.py`, `utils.py` | Contract tests (`tests/test_bigquery_compatibility.py`, `tests/test_normalization/test_output_contracts.py`, `tests/test_normalization/test_type_coercion.py`) |
| Release wheels/sdists contain only the exact allowlisted package sources and metadata | `pyproject.toml`, `hatch_build.py` | Release artifact gate (`tests/test_release_artifacts.py`) |
| All committed test fixtures are synthetic and free of PII/real ERP data | `tests/` | Hygiene test (`tests/test_fixture_hygiene.py`) + review |

## Anti-Slop Principles

- **One semantic owner per rule/schema:** Keep config coercion in `models.py`, plan resolution in `parse_plan.py`, and stream cursor policy in `_source.py`.
- **Extend before duplicating:** Check the Codebase Map before introducing parallel XML readers, stream wrappers, or normalizers.
- **Make invalid states unrepresentable:** Validate bounds and enum coercion at dataclass construction (`__post_init__`); raise typed `MessyXlsxError` subclasses instead of leaking raw stdlib/backend exceptions.
- **Delete dead code:** Remove unused helpers, stale mocks, and duplicate fixtures instead of carrying compatibility shims without callers.

## Failure Posture

- **Typed error hierarchy:** All library failures surface as `MessyXlsxError` (`FileError`, `FormatError`, `StructureError`, `NormalizationError`, `FormulaError`, `CircularReferenceError`, `UnsupportedFunctionError`) with structured `.to_dict()` payloads and pickle-safe serialization.
- **Fallback chain:** `XLSXHandler` uses `python-calamine` for fast cached reads (after bounded XML validation) and falls back to `openpyxl` for formulas, hidden-coordinate filtering, oversized integers (`>= 2^53`), or selective XML repair. `XLSHandler` tries `python-calamine` and falls back directly to `xlrd.open_workbook()` (avoiding pandas' deprecated `engine="xlrd"`). Multi-sheet `to_dataframes(include_errors=True)` isolates per-sheet errors without aborting healthy sheets.
- **Remaining risks & debt:** Tracked explicitly in [docs/RISKS.md](RISKS.md).
