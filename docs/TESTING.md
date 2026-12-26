# Testing Strategy

> Owns: Quality gates, "only the right tests" architecture, change-type proof expectations, validation evidence rules, test layers, and test integrity. Update when: required checks, test layers, or verification standards change.

## Core Philosophy: Only the Right Tests

Every test in `messy-xlsx` must earn its keep by guarding a **real user-facing contract, data-fidelity invariant, security boundary, or resource budget** — never by testing dataclass boilerplate, mocking away the real library under test, or asserting weak smoke checks (`len(df) > 0`) that let silent data corruption pass green.

- **Exact oracles over smoke checks:** Prefer `pd.testing.assert_frame_equal(..., check_exact=True)` or exact schema/dtype/value/error assertions against ground truth.
- **No fabricated backend mocks:** Never mock optional backends (`formulas`, `xlrd`, `python-calamine`) with invented object shapes; exercise the real installed package (guarded with `pytest.importorskip` only when optional) alongside an explicit missing-dependency degradation test.
- **Consolidate over duplicate:** Keep one canonical home per invariant; delete version-anchored grab-bags and redundant fixtures once their unique contracts live in the owning suite.
- **Zero PII in test data:** All fixtures (committed `.xlsx` files and in-code builders) must use synthetic data only, verified automatically by `tests/test_fixture_hygiene.py`.

## Six-Layer Comprehensive Testing Pyramid

1. **Pure Invariant & Algebraic Property Layer (Hypothesis)**
   - **Owns:** Fast, deterministic algebraic and metamorphic invariants across `utils.py`, `parse_plan.py`, `normalization/`, and round-trip workbook fidelity (`tests/test_property_based/`, `tests/test_normalization/test_properties.py`).
   - **Profiles (`tests/conftest.py`):** `dev` (50 examples, local DB), `ci` (`derandomize=True`, 40 examples, `database=None`, `deadline=None`), `nightly` (250 examples, randomized, `print_blob=True`). Avoid hardcoding tiny `max_examples` on pure-Python tests so profiles can scale depth.
   - **Key invariants:** Normalization idempotency (`norm(norm(df)) == norm(df)`), Arrow/BigQuery exportability (`pa.Table.from_pandas(...).validate(full=True)`), row-order invariance, non-mutation of inputs/configs, sanitizer idempotency + reserved-word exclusion, wide-frame `_column_runs` equivalence (`>=64` cols), and `compile_parse_plan` purity.

2. **Deterministic In-Code Perturbation & Ground-Truth Oracle Layer**
   - **Owns:** Composable messy-spreadsheet testing where a known clean DataFrame is perturbed in-memory (preambles, offsets, merged headers, hidden rows/cols, mixed locales, unicode whitespace, footers, multi-tables, ragged rows) and compared against the exact expected DataFrame.
   - **Why:** Reproducible, zero binary bloat, zero opaque committed clones, and catches silent failures (header-to-row-0 leaks, numeric-to-string collapse, DD/MM date flips, footer bleed-through) that weak corpus smoke tests miss.

3. **Adversarial Security, Malformed & Resource-Budget Layer**
   - **Owns:** Untrusted file/stream hardening (`tests/test_parsing/test_ooxml_security.py`, `test_ooxml_validation.py`, `test_manifest_recovery.py`, `tests/test_edge_cases/test_malformed_files.py`, `test_slice4_contracts.py`, `tests/test_resource_lifecycle.py`).
   - **Must prove:** DTD/XXE/entity-expansion rejection across *all* OOXML parts (`workbook.xml`, `sheet*.xml`, `sharedStrings.xml`, `[Content_Types].xml`, `.rels`), ZIP bomb & spoofed `ZipInfo.file_size` counting-stream caps, linear-time XML repair (no ReDoS), sparse `XFD1048576` / full-sheet merge memory caps, `.rels` path traversal rejection, CSV NUL-byte safety, HTML/XML2003/encrypted-OLE2 format spoofing on both paths and streams, and zero FD/`TMPDIR` leaks on both success and exception paths.

4. **Cross-API, Multi-Engine & Source-Boundary Differential Layer**
   - **Owns:** Exact parity across engines (`unbatched Calamine == batched Calamine == OpenPyXL`, `Calamine XLS == direct xlrd XLS` with zero `FutureWarning`/`Pandas4Warning`), across public APIs (`read_excel == MessyWorkbook.to_dataframe == read_all_sheets == open_views().normalized == read_excel_tables`), and across input types (`str`, `Path`, `os.PathLike`, `BytesIO`, `io.BufferedReader`, `SpooledTemporaryFile` in-memory & rolled-over, non-seekable streams), plus multi-threaded concurrency (`ThreadPoolExecutor`) with `StructureCache` and `ContextVar` isolation.

5. **Optional-Dependency & Packaging Matrix Layer**
   - **Owns:** Real unmocked `[formulas]` (`tests/test_formulas/test_engine.py`) and `[xls]` (`tests/test_parsing/test_xls_handler.py`) integration tests, **core-only** (`pip install -e ".[dev]"` without `[all]`, CI `test-core` job) pytest verification proving zero hard imports of optional packages, downstream PEP 561 strict `mypy` verification (`tests/test_typing_contracts.py` + CI wheel smoke check), `tests/test_release_artifacts.py`, `tests/package_smoke.py`, and `tests/test_release_parity.py` (pinned to `v0.13.0`).

6. **Deterministic Efficiency & Benchmark Layer**
   - **Owns:** Structural efficiency guards (`tests/test_structure_efficiency.py`, `tests/test_xlsx_reader_efficiency.py`, `tests/test_parsing/test_xlsx_batches.py`, `tests/test_parsing/test_sheet_views.py`) asserting deterministic invariants (archive open counts, XML parse counts, bounded `WeakSet` live rows, bounded sample lists — never flaky wall-clock thresholds), with `pytest-benchmark` kept strictly for `make benchmark` (`--benchmark-only`) while CI and `make test` pass `--benchmark-disable`.

## Quality Gates

Reference commands live in [AGENTS.md](../AGENTS.md#commands) and [docs/DEVELOPMENT.md](DEVELOPMENT.md).

| Stage | Required Automated Checks | Required Manual / Runtime Checks |
| --- | --- | --- |
| Local / inner loop | Targeted `pytest ... --benchmark-disable`, `make test-contracts`, `make lint`, `make typecheck` | None |
| Pull request | `make ci`, `make docs-build`, `make harness`, `bandit` + `pip-audit`, `make test-release-parity`, wheel/sdist build + `make test-artifacts` + `package_smoke.py` | Review proof against acceptance criteria & diff hygiene |
| Merge to `main` | Full OS×Python CI matrix + `test-core` + `lint` + `security` + `docs` + `build` (with PEP 561 wheel mypy) + `harness.yml` green | Maintainer review on protected paths |
| Release / PyPI publish | `publish.yml` calling full `test.yml`, exact wheel/sdist SHA verification, Trusted Publishing upload | Verify published wheel install + smoke check |

## Change-Type Proof Matrix

| Change Type | Minimum Required Proof |
| --- | --- |
| Bug fix | Red/Green reproduction test (fails before fix, passes after) + `make test-contracts` + `make harness` |
| Parser / detection / normalization change | Exact DataFrame + dtype/Arrow parity tests across affected formats/engines + `make ci` + `make test-release-parity` |
| Public API / config / contract change | `tests/test_api_compatibility.py` + `tests/test_public_contracts.py` + `tests/test_typing_contracts.py` + `docs/site/` sync |
| Security / OOXML / trust-boundary change | Negative adversarial tests at the real parser boundary (no mocks) + `bandit` + `make ci` |
| Packaging / build / `.gitignore` change | `python -m build && twine check dist/* && make test-artifacts` + wheel/sdist venv `python tests/package_smoke.py` (or `--allow-editable` in editable dev venv) |
| Refactor | Existing contract & property tests pass unchanged (`make ci`) |
| Docs-only | `make docs-build` + `make harness` |

## Validation Evidence

- Attach claim-matched evidence: exact commands run, exit status, and concise observed output (pass/fail counts, coverage, warnings) in the PR description or task summary.
- Never report a check as passing without running it after the final edit.

## Proof Integrity & Anti-Cheating Rules

- **Never weaken checks to go green:** Do not delete/skip failing assertions, add blanket ignores, suppress types/lints, or mock away the unit under test; if a contract legitimately changed, document why and update the owning doc in the same change.
- **Prove at the right boundary (avoid false proxies):** Mocked backend tests != working optional extra; smoke `len(df) > 0` != accurate parsing; coverage % != data fidelity; `mypy --ignore-missing-imports` != valid downstream PEP 561 typing.
- **Promote recurring failures to validators:** Every escaped bug class or hygiene leak (e.g., fixture PII, cache bleed, pandas 3 `StringDtype` / `Pandas4Warning` drift) must be promoted into an automated test or sensor.

## Current Baseline & Remaining Backlog

- **Hardened baseline (post Slices 1–7 + 5-auditor verification pass):** `1,817` tests passing with zero `FutureWarning`/`Pandas4Warning`s, `95.81%` line (`5,516/5,757`) / `93.18%` branch / `94.76%` combined coverage (`--cov-branch`), strict `mypy --no-incremental src/messy_xlsx/` 0 issues, downstream PEP 561 `mypy --strict` verified against the built wheel, core-only (`[dev]` without `[all]`) contract suite green (`1,343+` passed), and independent openpyxl-backed `v0.13.0` release parity verified across all 63 tracked workbooks (`6` independently proven date-normalization fixes, `0` unexpected differences).
- **Automated isolation & hygiene:** `tests/conftest.py` registers `dev`/`ci`/`nightly` Hypothesis profiles and clears the global `StructureCache` around every test; `tests/test_fixture_hygiene.py` enforces zero PII/ERP artifacts across committed fixtures; `tests/test_api_compatibility.py` locks all 33 symbols in `__all__` and every public signature/default/enum/property.
- **Deferred cleanup tracked in [docs/RISKS.md](RISKS.md):** Consolidating the 8 byte-identical `.xlsx` duplicates in `tests/samples_messy/` & `tests/generated_messy/` into deterministic in-code builders.

See [tests/README.md](../tests/README.md) for corpus layout and failure reproduction helpers.
