# Plan: Full Codebase Hardening, Data-Fidelity Fixes & CI Maturity (`v0.13.x`)

- **Status:** `Shipped`
- **Size:** `Large`
- **Owner / Approver:** `@ivan-loh`
- **Updated:** `2026-12-26`

## 1. Problem, Scope & Non-Goals

- **Problem:** The 22-subagent v0.13.0 audit uncovered confirmed P0/P1 defects in `src/messy_xlsx/` across untrusted OOXML security/DoS, silent numeric and date corruption, pandas 3 `pd.NA` row-filter data loss, PyArrow crashes, format/structure/lifecycle edge cases, a 100% broken `[formulas]` extra, impending pandas 4.0 `xlrd` removal, PEP 561 downstream typing errors, and CI workflow gaps. After 8 additional specialist subagents double-checked all 7 slices against the live codebase (closing every subtle gap/trap), we execute Slices 1–7 cleanly against our 1,738-test (98.09% line / 95.89% branch) safety net.
- **In scope:** All `Open` Risk Register & hardening defects tracked in `docs/RISKS.md`, delivered in 7 strictly verified slices (red/green reproduction test first for every bug, zero public API breakage):
  1. **Slice 1 — Untrusted OOXML Security & DoS Hardening (ADR 0001):** Universal DTD/entity rejection across all 7 Expat sites (`_ooxml.py`, `_window.py`, `structure_analyzer.py`) plus `defusedxml.ElementTree.iterparse(..., forbid_dtd=True)` in `_worksheet.py`; counting-stream `8 MiB` decompressed byte caps (`_excel_reader._part`, `_ooxml.py`); spoofed-HUGE `file_size` + lowercase `[A-Za-z]` ref fixes in `structure_analyzer._inspect_xml`; linear-time byte scanner in `_ooxml._repair_tag()` (eliminating quadratic ReDoS); skip `_extend_rows` on `merge_strategy="skip"`; `25_000_000`-cell hard grid-materialization cap enforced *before* Calamine `get_sheet_by_name()` (`calamine_sheet`, `validate_worksheet`) and across `_batched_frame`, `_read_table`, `_native_rows`, `_read_rows` (3 checks preserving bounded `cell_range`), `_extend_rows`, and `_window._read_cells`, plus clamping `max(1, int(attrs["min"]))` on hidden column ranges.
  2. **Slice 2 — Silent Numeric & Date Normalization Fixes:** Align `normalization/numbers.py` and `detection/locale_detector.py` (anchored 3+ decimal/thousands regexes, reject leading `0` & invalid multi-group tokens like `192.168.1.1`/`1.2.3`/`2024.01.15`/`1,2,300`, keep `[1-9]\d{0,2}[.,]\d{3}` ambiguous, strip currency/sign/parens before locale voting, add `Decimal` to `already_numeric` and exclude non-`str` from locale voting); align `normalization/dates.py` and `normalization/type_inference.py` (snake_case+camelCase token precedence fixing `order_date`/`transaction_date`/`sales_date`/`expiration_date`/`entered_stage_datetime` while protecting `birth_year`/`lead_time`/`candidate`/`days_outstanding`; guard `"Jan-24"` -> year `0001` & time-only -> `date.today()` across full columns on `"mixed"` parses; raise unhinted Excel serial floor to `18264` while keeping `1` for explicit `"DATE"`/`"TIMESTAMP"` hints; optional `hint: str = ""` on `_text_date_format` & `_looks_like_text_dates`).
  3. **Slice 3 — Pandas 3 `pd.NA` Safety, `ArrowDtype` & PyArrow Type Coercion:** Column-by-column NA-safe `drop_regex` (no `df.apply(axis=1)` int->float upcasting, no `<NA>`/`NaT` match, no RE2 crash) and Kleene/NA-safe + duplicate-column-safe `drop_conditions` in `workbook.py`; PyArrow-safe handling in `type_coercion.py` for `[datetime, date]`/`[date, datetime]`, `[tz, naive]`, `int` outside `int64`, `uint64`/`UInt64 > 2**63-1`, non-finite/`>76`-precision `Decimal`, `complex`, nested `ArrowDtype`, mixed `Categorical`, `SparseDtype`, `ArrowDtype(pa.string_view())`, and `pd.NaT` post-stringify cleanup (preserving native `timedelta64`); fix `ArrowDtype` crashes/skips across `dates.py` (`sample % 1 == 0`), `numbers.py`, `missing_values.py`, `whitespace.py`, and `type_inference.py:detect_type_contamination`.
  4. **Slice 4 — Format Detection, Window, Structure, Source & Lifecycle Edge Cases:** Stdlib CFB `EncryptionInfo` detection in `format_detector.py` + `is_encrypted` check in `workbook._initialize_source`; `BytesIO` HTML/XML2003-as-XLS guard via generalized `is_delimited_table(Path | SourceHandle)` + UTF-16 BOM fix; CSV `None` no-split mode preserving legacy `"\x00"` overrides (`test_uploads.py:39`) without truncating NUL bytes + `_raw_csv` 1-cell banner fix; extensionless/non-`.xlsx` disk OOXML check at all 3 sites (`_source.py`, `workbook.py`, `_worksheet.py`); omitted `<row r>` fix at all 3 sites (`_window.py`, `_worksheet.py`, `structure_analyzer.py`); `StructureAnalyzer` explicit empty-string `IndexError` fix, exact column-index dense 27-col fix, Strict OOXML & chartsheet support; `wb.worksheets[0]` in `_resolve_worksheet`, post-close `MessyWorkbook` guard (`getattr(self, "_closed", False)`), source-scoped `share_workbook(source=...)`, `MultiSheetOptions(sheets=[])`, and `UnsupportedFunctionError.__reduce__`.
  5. **Slice 5 — Real `messy-xlsx[formulas]` Integration & Stream Support (ADR 0002):** Fix `FormulaEngine` against real `formulas>=1.3.4` `Solution` API (proper `XlError`/`sh.EMPTY`/`np.generic`/multi-cell `Ranges` unwrapping, cached `Solution`, in-memory `BytesIO` + `_FormulaWorkbookReader(WorkbookReader)` with `keep_links=False` and cleared `_date_formats`, unresolved external-link & missing-sheet `data_nodes` bound to `=#REF!` before `anchors()`/`assemble()`/`inverse_references()`, per-cell compile error isolation, `register_function` scalar-unwrapping adapter, real `simple_cycles` circular-ref delegation), fix `workbook.py:get_cell()` `ArrayFormula`/`DataTableFormula` handling, pass path on path-backed workbooks and `BytesIO` on streams, remove dead `xlcalculator` references, and replace fabricated mocks with real unmocked integration tests + core-only degradation tests.
  6. **Slice 6 — Pandas 4 Future-Proofing & PEP 561 Downstream Typing:** Replace deprecated `pd.ExcelFile(..., engine="xlrd")` fallback with direct `xlrd.open_workbook()` (`_XlrdBook` adapter, `logfile=io.StringIO()`, `formatting_info=False`, empty-stream guard, all 7 cell types with `np.nan`/time-only parity, zero `Pandas4Warning`); widen public annotations (`SourceInput = str | Path | os.PathLike[str] | BinaryIO | IO[bytes]` on workbook/top-level readers; `PathInput = str | Path | os.PathLike[str]` on `MultiSheetParser`/`read_all_sheets`/`analyze_excel`; `@overload` on `MessyWorkbook.to_dataframes()`; `dict[str, Any]` in `sheet.py:30`; keep `__version__` unannotated for `publish.yml` and `__all__` strictly unchanged) and verify downstream wheel `mypy --config-file=/dev/null --strict`.
  7. **Slice 7 — CI, Packaging, Release Parity & Gate 2 Compounding:** Harden `.github/workflows/test.yml` (`persist-credentials: false`, drop `--ignore-missing-imports`, `--benchmark-disable --cov-branch --cov-report=xml`, `test-core` job in `build.needs`, downstream PEP 561 wheel mypy step), `Makefile`, `pyproject.toml` (`mkdocs>=1.6,<2`, remove `xlcalculator.*`), `.pre-commit-config.yaml` (`ruff-pre-commit` bump + `id: ruff-check`), reconcile `tests/test_release_parity.py` cleanly against `v0.13.0` (dropping obsolete `v0.11.0` shim and recording verified improvements), sync all owning docs (`docs/{RISKS,ARCHITECTURE,SECURITY,TESTING,DEVELOPMENT,DECISIONS}.md`, `tests/README.md`), and run full Gate 2 verification.
- **Non-goals (explicitly deferred):**
  - Breaking any public API signature, export, positional prefix, default, or enum locked in `tests/test_api_compatibility.py`.
  - Adding `.xlsb` support, workbook writing, or Polars/DuckDB native adapters.
  - Pre-1.0 cleanup deferred in `docs/RISKS.md`: refactoring the 3 remaining `C901` complexity exemptions, regenerating the committed `generated_messy/` corpus / deduplicating its 8 cloned `.xlsx` fixtures, removing unused pre-1.0 config fields (`SheetConfig.multi_row_headers`, etc.), or altering non-ASCII/multi-row header scoring weights.
  - Running `git commit`, `git push`, tagging, or publishing to PyPI without explicit owner instruction.

## 2. Acceptance Criteria

- [x] **AC-1 (API Compatibility):** `tests/test_api_compatibility.py` and `tests/test_public_contracts.py` pass 100% unchanged after every slice.
- [x] **AC-2 (Security & DoS — Slice 1):** Red/green tests prove DTD/entity rejection on all OOXML parts, spoofed `ZipInfo.file_size` counting-stream rejection, linear-time malformed XML repair (no ReDoS), and bounded rejection/handling of `XFD1048576` & full-sheet `<mergeCell>` without OOM.
- [x] **AC-3 (Data Fidelity — Slices 2 & 3):** Red/green tests prove 3+ decimal floats, `de_DE` non-numeric strings, currency/negative locale voting, partial/time-only/named date columns, pandas 3 `pd.NA` row drops, and PyArrow `[datetime, date]` / huge-int round-trips all behave accurately with zero silent corruption.
- [x] **AC-4 (Edge Cases & Lifecycle — Slice 4):** Red/green tests prove every format-spoofing, omitted-`<row r>`, empty-string `StructureAnalyzer`, `wb.worksheets[0]`, nested `share_workbook`, post-close `get_cell`, `sheets=[]`, extensionless OOXML, and `pickle` fix passes with zero FD/`TMPDIR`/cursor leaks.
- [x] **AC-5 (Real `[formulas]` — Slice 5):** Real unmocked `formulas>=1.3.4` tests evaluate live Excel formulas on both file paths and `BytesIO` streams, block external workbook links, and degrade cleanly in core-only venvs without `formulas` installed.
- [x] **AC-6 (Pandas 4 & PEP 561 — Slice 6):** Zero `Pandas4Warning` warnings across the entire test suite; downstream `mypy` typechecks user code passing `Path` and `BytesIO` against the installed wheel with exit 0.
- [x] **AC-7 (Full Gate — Slice 7):** Full `pytest` (`1,804 passed`, `95.24%` combined / `96.27%` line / `92.38%` branch across the expanded hardened codebase), `make test-contracts` (`1,400 passed`), core-only wheel contract run (`1,343 passed, 57 skipped`), `ruff check`/`format --check`, strict `mypy --no-incremental src/messy_xlsx/`, `bandit`, `pip-audit`, `mkdocs build --strict`, `python -m build` + `twine check` + `test_release_artifacts.py` + `package_smoke.py` + wheel PEP 561 `mypy --strict`, reconciled `v0.13.0` `test_release_parity.py`, and `sh scripts/check-harness.sh` (0 errors, 0 warnings) all exit 0.

## 3. Technical Approach & Affected Areas

- **Approach:** Execute one slice at a time with strict Red -> Green -> Full-Contract-Gate discipline: write failing reproduction test(s) first, implement minimal surgical fix in `src/messy_xlsx/`, run targeted tests + `make test-contracts` + `ruff` + strict `mypy` before advancing to the next slice.
- **Affected areas:**
  - `src/messy_xlsx/{_ooxml,_excel_reader,_window,_worksheet,_source,workbook,multi_sheet,exceptions,__init__}.py`
  - `src/messy_xlsx/detection/{format_detector,structure_analyzer,locale_detector}.py`
  - `src/messy_xlsx/parsing/{xlsx_handler,xls_handler,csv_handler}.py`
  - `src/messy_xlsx/normalization/{numbers,dates,type_coercion,missing_values,pipeline}.py`
  - `src/messy_xlsx/formulas/engine.py`
  - `tests/`, `pyproject.toml`, `.github/workflows/test.yml`, `.pre-commit-config.yaml`, `docs/{RISKS,ARCHITECTURE,SECURITY,TESTING,DECISIONS}.md`
- **Security / Ops / ADR impact:**
  - [ADR 0001](../adr/0001-untrusted-ooxml-resource-and-xml-limits.md) (`Accepted`) — untrusted OOXML resource & XML limits.
  - [ADR 0002](../adr/0002-optional-formulas-backend-policy.md) (`Accepted`) — optional `messy-xlsx[formulas]` backend policy.

## 4. Non-Breaking Invariants & Rollback

- **Must not break:**
  - All 33 symbols in `messy_xlsx.__all__`, signatures, positional argument order, defaults, and enums (`tests/test_api_compatibility.py`).
  - Caller stream ownership & cursor restoration on success and error (`tests/test_source_handle.py`, `tests/test_resource_lifecycle.py`).
  - Non-mutation of `SheetConfig`, `MultiSheetOptions`, and input files on disk.
  - Core-only installability without `[formulas]` or `[xls]` (`1,288+` contract tests passing).
  - Exact wheel/sdist allowlist (`tests/test_release_artifacts.py`) and zero PII (`tests/test_fixture_hygiene.py`).
- **Rollback:** All slices are organized into discrete local commits on `main` (unpushed) and can be reverted cleanly per commit (`git revert <sha>`).

> **Gate 1 — Spec & Plan Approval:** Stop here until the owner approves Sections 1–4 (and sets `Status` to `Approved`, or explicitly instructs you to mark it `Approved`). Do not edit implementation code before approval.

## 5. Living Progress, Decisions & Handoff

- [x] Slice 1: Untrusted OOXML security, DTD, counting-stream, ReDoS & 25M-cell grid cap — verify: `pytest tests/test_parsing/ tests/test_edge_cases/ && make test-contracts`
- [x] Slice 2: Silent numeric & date normalization corruption fixes — verify: `pytest tests/test_normalization/ tests/test_detection/test_locale_detector.py && make test-contracts`
- [x] Slice 3: Pandas 3 `pd.NA` row-filter safety & PyArrow type coercion fixes — verify: `pytest tests/test_normalization/ tests/test_bigquery_compatibility.py && make test-contracts`
- [x] Slice 4: Format detection, window, structure, source & lifecycle edge-case fixes — verify: `pytest tests/test_detection/ tests/test_parsing/ tests/test_resource_lifecycle.py tests/test_source_handle*.py && make test-contracts`
- [x] Slice 5: Real `formulas>=1.3.4` engine fix, external-link block, stream support & unmocked tests — verify: `pytest tests/test_formulas/ tests/test_configurations/test_formula_modes.py tests/test_parsing/test_formula_contracts.py && make test-contracts`
- [x] Slice 6: Direct `xlrd` (zero `Pandas4Warning`) + PEP 561 public typing & wheel mypy check — verify: `mypy --no-incremental src/messy_xlsx/ && pytest tests/test_parsing/test_xls_handler.py && make test-contracts`
- [x] Slice 7: CI workflow hardening, release parity reconciliation, docs sync & full Gate 2 verification — verify: full `make ci && make docs-build && make harness` + wheel smoke + core-only run + parity
- **Decisions & surprises:**
  - `2026-12-26`: Owner confirmed `docs/PRD.md` scope/non-goals, GitHub PVR-only `SECURITY.md`, ADR 0001 (smart bounding + 25M-cell cap), ADR 0002 (fix `formulas>=1.3` & drop `xlcalculator`), and preserving 100% public API compatibility while fixing confirmed data-corruption bugs and reconciling `test_release_parity.py`.
  - `2026-12-26`: 8 specialist subagents audited all 7 slices against live code & real `formulas==1.3.4`/`pandas 3.1.2`/`xlrd 2.0.2`; every gap/trap integrated before coding (Calamine Rust OOM pre-check, `_worksheet.py` `forbid_dtd=True`, `type_inference.py`, `ArrowDtype`, Strict OOXML/chartsheets, `_raw_csv` banner, `formulas` `XlError`/`sh.EMPTY`/`ArrayFormula`/external-link `#REF!` binding, `PathInput` vs `SourceInput`, `publish.yml` `ast.Assign`, `no_site_packages` wheel mypy).
  - `2026-12-26`: All 7 slices plus a 5-subagent adversarial post-commit verification pass completed and verified (`ruff`, strict `mypy`, `bandit`, `pip-audit`, `mkdocs build --strict`, `check-harness.sh --strict`, full pytest + branch coverage, wheel/sdist/core-only/PEP 561 mypy, and independent `v0.13.0` release parity). ADR 0001 and ADR 0002 flipped to `Accepted` with owner approval; commits remain local on `main` awaiting push/release.
- **Next handoff:** Ready for `git push` / `v0.14.0` release when the owner decides.

## 6. Gate 2 — Ship & Compound

- [x] All ACs verified; exact command + outcome evidence pasted in task summary
- [x] Durable behavior, architecture, security, and testing changes compounded into owning `docs/*.md`
- [x] ADR 0001 and ADR 0002 reviewed/updated per `docs/DECISIONS.md` (`Accepted` by owner)
- [x] Resolved items closed in `docs/RISKS.md`
- [x] `Status` flipped to `Shipped` upon completion
