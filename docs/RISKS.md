# Risks, Hardening & Technical Debt

> Owns: Active delivery/security risks, coarse subsystem hardening maturity, deliberate shortcuts/tech debt, assumptions, and external vendor risk exposure. Update when: risks emerge/close, subsystems harden, or shortcuts are taken/paid down.

## Risk Register

Active threats, defects, and external-ecosystem risks. Resolved items from the v0.13.0 audit (Slices 1–7) have been retired into live tests, [docs/SECURITY.md](SECURITY.md), and [ADR 0001](adr/0001-untrusted-ooxml-resource-and-xml-limits.md) / [ADR 0002](adr/0002-optional-formulas-backend-policy.md).
`Severity:` `Critical` | `High` | `Medium` | `Low` · `Status:` `Open` | `Mitigating` | `Accepted`

| Risk | Severity | Status | Owner | Mitigation / Next Action |
| --- | --- | --- | --- | --- |
| Upstream `mkdocs-material` maintenance horizon (May 2027 EOL) and `mkdocs 2.0` incompatibility | `Low` | `Mitigating` | `@ivan-loh` | `pyproject.toml` caps `mkdocs>=1.6,<2`; evaluate migrating `docs/site/` to Zensical or an alternative static generator before May 2027. |
| Optional `formulas` library EUPL-1.2 license & upstream quirks (e.g., sheet names containing literal single quotes in `ExcelModel.add_sheet`) | `Low` | `Accepted` | `@ivan-loh` | Kept strictly opt-in (`messy-xlsx[formulas]`), isolated to single-cell `get_cell()` evaluation, external links blocked (`#REF!`), per-cell compile failures isolated. See [ADR 0002](adr/0002-optional-formulas-backend-policy.md). |
| Non-ASCII / multi-row header scoring heuristics remain English-biased in `StructureAnalyzer` | `Low` | `Accepted` | `@ivan-loh` | Callers can override via `SheetConfig(header_patterns=..., header_rows=...)`; revisit heuristic weighting before `1.0.0`. |

## Area Hardening Status

| Area / Subsystem | Maturity | Main Gaps to Next Stage | Owner |
| --- | --- | --- | --- |
| Core Workbook, Source Handle & Lifecycle | `Stable` | All P0/P1 lifecycle, pandas 3 `pd.NA` row-filter, post-close guard, extensionless OOXML, and `share_workbook` scoping fixes shipped; keep `C901` refactor incremental | `@ivan-loh` |
| Parsing & OOXML Recovery (`xlsx`/`xls`/`csv`) | `Stable` | DTD rejection, 8 MiB counting-stream cap, linear XML repair, 25M-cell grid cap, Strict OOXML, chartsheet, direct `xlrd` (zero `Pandas4Warning`), and CSV NUL/banner fixes shipped | `@ivan-loh` |
| Structure, Header & Locale Detection | `Stable` | OLE2 `EncryptionInfo`, stream HTML/XML2003 guard, exact column-width scan, empty-string guard, and 3+ decimal / currency locale voting shipped; non-ASCII header weights deferred pre-1.0 | `@ivan-loh` |
| Normalization & BigQuery Compatibility | `Stable` | 3+ decimal, `de_DE` non-numeric rejection, date tokenization/guards, `ArrowDtype` support, and PyArrow coercion edge cases shipped and verified | `@ivan-loh` |
| Optional Formula Engine (`formulas`) | `Beta` | Rewritten for real `formulas>=1.3.4` `Solution` API with `BytesIO` stream support, `ArrayFormula`/`DataTableFormula` handling, circular-ref strategies, external-link `#REF!` blocking, and real unmocked integration tests; upstream single-quote sheet-name quirk remains | `@ivan-loh` |
| CI, Packaging & Harness | `Stable` | `persist-credentials: false`, core-only `test-core` job, downstream PEP 561 wheel `mypy --strict`, `--benchmark-disable --cov-branch --cov-report=xml`, `v0.13.0` release parity, and `ruff-pre-commit` `v0.17.8` wired | `@ivan-loh` |

## Technical Debt & Shortcuts

| Shortcut / Debt | Location | Paydown Trigger | Owner |
| --- | --- | --- | --- |
| `C901` complexity exemptions remaining on `structure_analyzer.py`, `csv_handler.py`, and `workbook.py` | `pyproject.toml`, `src/messy_xlsx/` | Refactor incrementally when touching affected functions | `@ivan-loh` |
| Opaque committed `generated_messy/` corpus (missing generator script) + 8 byte-identical `.xlsx` duplicates | `tests/` | Consolidate into deterministic in-code perturbation builders + golden manifest | `@ivan-loh` |
| Unused public/config fields (`SheetConfig.multi_row_headers`, `ParseOptions.{parse_dates,chunk_size,preserve_formatting}`, `DataType.FORMULA`) and dead `base_handler.py` helpers | `src/messy_xlsx/models.py`, `parsing/base_handler.py` | Wire or deprecate with notice before `1.0.0` | `@ivan-loh` |

## Assumptions & External Dependencies

- **Assumptions:** Library targets Python `>=3.11` and `pandas>=3.0.0` (`StringDtype` default) with PyArrow/BigQuery-compatible flat column output as primary downstream consumer.
- **External dependency exposure:** Relies on `python-calamine` (Rust/PyO3 fast reader; fallback to `openpyxl` handles panics/edge cases), `openpyxl` (unmaintained `read_only` chartsheet bug — guarded in `_excel_reader.py`), direct `xlrd>=2.0.2` (pandas 4.0 safe), `defusedxml`, and optional `formulas>=1.3.4` (EUPL-1.2 licensed; strictly opt-in).
