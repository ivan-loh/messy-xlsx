# ADR 0002: Optional `messy-xlsx[formulas]` Backend Policy

- **Date:** `2026-12-26`
- **Status:** `Accepted`
- **Deciders:** `@ivan-loh` (human approver)
- **Supersedes / Superseded by:** `None`

## Context

`messy-xlsx` exposes an optional extra `pip install messy-xlsx[formulas]` (`formulas>=1.3.4`) used strictly as a single-cell evaluation fallback inside `MessyWorkbook.get_cell()` (DataFrame reads never invoke live formula recalculation).

The v0.13.0 audit revealed three critical issues in `src/messy_xlsx/formulas/engine.py`:
1. **100% broken against real `formulas==1.3.4`:** `_evaluate_formula()` discards the `Solution` dict returned by `self._formulas_model.calculate()` and indexes `self._formulas_model.books` with a nonexistent nested dict shape, returning `#UNSUPPORTED` for trivial formulas like `=A1+B1`. Existing unit tests hid this by mocking `formulas` with a fabricated `SimpleNamespace`.
2. **Security hazard & missing stream support:** `formulas.ExcelModel().loads()` can follow external workbook links on the local filesystem if not blocked, and `MessyWorkbook` skips `load_workbook()` entirely when opened from a `BytesIO` stream (`self._file_path is None`).
3. **Dead `xlcalculator` ghost code:** `xlcalculator` is unmaintained upstream, omitted from `pyproject.toml` extras, and never tested against a real installation.

## Decision

1. **Fix and standardize on real `formulas>=1.3.4`:**
   - Parse and resolve evaluated results from the actual `Solution` mapping returned by `ExcelModel.calculate()`, properly unwrapping `XlError` -> `str(val)`, `schedula.EMPTY` -> `None`, `np.generic` -> `.item()`, and multi-cell `Ranges` / `ArrayFormula` range keys, caching the `Solution` per workbook so `calculate()` runs once instead of on every `get_cell()`.
   - **Block external workbook links completely:** Load workbooks in memory via `_FormulaWorkbookReader(WorkbookReader)` (`keep_links=False` to prevent `osp.realpath` filesystem probes, clearing `wb._date_formats = set()` in `read_worksheets()` so serial dates stay numeric) and bind unresolved external / missing-sheet `data_nodes` to `=#REF!` before `finish(complete=False)` (preventing both local file reads and silent `0` results, while suppressing `tqdm` stderr output).
   - **Support binary streams (`BytesIO` / non-path sources)** via in-memory loading when `self._source_handle.path is None` (still passing `path` for path-backed workbooks to preserve existing call contracts), isolate per-cell compile failures, wrap `register_function` with a `Ranges`/scalar-unwrapping adapter, handle `ArrayFormula`/`DataTableFormula` in `MessyWorkbook.get_cell()`, and detect real circular cycles via `simple_cycles` to delegate to `_handle_circular_ref`.
   - **Remove dead `xlcalculator` references** from `FormulaEngine` and `pyproject.toml` mypy overrides (keeping `FormulaEngine`'s public methods, properties, `FormulaConfig`, `FormulaEvaluationMode`, `CircularRefStrategy`, and `is_available` backward-compatible).
2. **Test against real `formulas`:** Replace fabricated `formulas` mocks in `tests/test_formulas/` with real unmocked integration tests (guarded with `pytest.importorskip("formulas")`), alongside explicit missing-dependency degradation tests for core-only installs.

## Rationale & Alternatives Considered

- **Chosen (Fix `formulas>=1.3.4`, block external links, drop dead `xlcalculator`):** Honors the documented `messy-xlsx[formulas]` extra, eliminates a real local-file-read security risk, removes dead unmaintained dependency paths, and backs the feature with unmocked tests.
- **Rejected — Keep `xlcalculator` fallback:** `xlcalculator` is unmaintained and incompatible with modern dependency stacks; keeping dead branches invites mock-only test theater.
- **Rejected — Remove `[formulas]` extra:** Would be a breaking change for callers who install `messy-xlsx[formulas]` and rely on `FormulaEvaluationMode.CACHED_WITH_FALLBACK` / `ALWAYS_EVALUATE`.

## Consequences

- **Positive:** `messy-xlsx[formulas]` actually evaluates real Excel formulas (`=A1+B1`, `=SUM(...)`, cross-sheet refs) on both file paths and streams, safely blocked from external file access.
- **Negative / tradeoffs:** Internal attribute `FormulaEngine.xlcalc_available` is removed (not part of `__all__`, never documented publicly; `is_available` and `formulas_available` remain intact). Callers still pay `formulas` model compilation cost only when live evaluation is actually triggered (`CACHED_WITH_FALLBACK` with missing cache, or `ALWAYS_EVALUATE`).

## Revisit Trigger

Revisit if `formulas` drops Python 3.12+/3.13+ support or introduces incompatible license/dependency constraints (EUPL-1.2).
