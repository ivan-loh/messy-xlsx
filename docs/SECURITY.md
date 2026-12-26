# Security Model & Controls

> Owns: System threat model, trust boundaries, concrete security baselines, and high-risk human approval gates. Update when: parsing boundaries, optional dependencies, release automation, or supply-chain controls change.

> **Visibility warning:** This file is committed to Git (world-readable in public repositories). Never store secrets, credentials, internal URLs, or unpatched exploit payloads here. Keep root [SECURITY.md](../SECURITY.md) in place so GitHub does not promote this file to the Security Policy tab.

## Scope & Assets

- **In scope:** Safe, bounded parsing of untrusted spreadsheet inputs (`.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv`, `.txt`, and binary streams), protection of caller files/streams and host memory/filesystem during parsing, PII-free public test fixtures, and PyPI package supply-chain integrity.
- **Out of scope:** `messy-xlsx` is an offline local Python library — it has no authentication server, user accounts, database, HTTP/webhook endpoints, CORS layer, or LLM/AI runtime features.

## Trust Boundaries & Threat Model

- **Primary trust boundary — untrusted spreadsheet ingress:** Callers routinely pass user-uploaded spreadsheets (`BytesIO`, `SpooledTemporaryFile`, temp files) from untrusted third parties.
  - **XML attacks (XXE / DTD / Billion Laughs):** Untrusted XML in `xl/workbook.xml`, `xl/worksheets/sheet*.xml`, `xl/sharedStrings.xml`, `[Content_Types].xml`, and `*.rels`.
  - **Resource exhaustion (DoS):** ZIP bombs / spoofed `ZipInfo.file_size`, sparse extreme coordinates (`XFD1048576`) or full-sheet `<mergeCell>` allocations, regex catastrophic backtracking (ReDoS) during XML repair, and unbounded formula evaluation.
  - **Filesystem / external link exposure:** Path traversal in `.rels` targets (`../../`), and external workbook links (`='[/path/to/secret.xlsx]Sheet1'!A1`, `=[1]Sheet1!A1`, or `=INDIRECT(...)`) passed to the optional formula backend.
  - **Format spoofing & silent data corruption:** HTML-as-XLS, XML 2003, encrypted OLE2 (`EncryptionInfo`) files, CSV NUL bytes, and downstream spreadsheet formula injection (`=`, `+`, `-`, `@` cells re-exported to Excel).
- **Secondary trust boundary — release & CI supply chain:** GitHub Actions workflows, PyPI package artifacts (`dist/*.whl`, `dist/*.tar.gz`), and optional third-party dependencies (`formulas`, `xlrd`, `python-calamine`, `openpyxl`, `pyarrow`).

## Security Baselines (Enforced)

- **XML & Archive Safety ([ADR 0001](adr/0001-untrusted-ooxml-resource-and-xml-limits.md)):**
  - Universal DTD/entity rejection across all XML parsers: shared `safe_expat_parser()` (`StartDoctypeDeclHandler`, `EntityDeclHandler`, `UnparsedEntityDeclHandler`, `NotationDeclHandler`) across `_ooxml.py`, `_window.py`, and `structure_analyzer.py`, plus `defusedxml.ElementTree` (`forbid_dtd=True`) in `_ooxml.py`, `_excel_reader.py`, and `_worksheet.py`.
  - Counting-stream `8 MiB` decompressed byte cap (`read_bounded_stream` / `read_bounded_part`) independent of spoofable `ZipInfo.file_size` headers, and linear-time byte scanning in `_ooxml._repair_tag()` (no quadratic ReDoS).
  - Hard `25_000_000`-cell grid materialization safety cap (`_MAX_GRID_CELLS`) enforced *before* Calamine dense Rust allocation (`validate_worksheet`, `calamine_sheet`) and across `_batched_frame`, `_read_table`, `_native_rows`, `_read_rows`, `_extend_rows`, and `_window._read_cells`; `_extend_rows` is skipped when `merge_strategy="skip"`; hidden column spans clamp `max(1, min)`.
- **Format-Spoofing & Stream Safety:** Stdlib OLE2 CFB directory inspection detects `EncryptionInfo` streams on encrypted OOXML workbooks and raises `FormatError`; HTML/XML2003-as-XLS spoofing is rejected on both paths and named binary streams; single-column CSV parsing preserves embedded NUL bytes without truncation.
- **Optional Formula Engine Isolation ([ADR 0002](adr/0002-optional-formulas-backend-policy.md)):** `FormulaEngine` loads workbooks in memory through `WorkbookReader` with `keep_links=False`, binds unresolved external workbook links and missing-sheet references to `=#REF!` before `finish(complete=False)`, isolates per-cell compilation failures, and never reads external workbooks from disk.
- **Read-Only Input Guarantee:** Parsing and in-memory OOXML recovery never modify caller files or close caller-owned binary streams.
- **No Secrets or PII in Repository / Fixtures:** Keep `.gitignore` blocking `.env`, keys, certs, and confidential patterns; keep every committed test fixture synthetic and PII-free (enforced by `tests/test_fixture_hygiene.py` and `scripts/check-harness.sh`).
- **Dependencies & CI Supply Chain (Anti-Slopsquatting):** Justify new packages vs stdlib/existing deps, human-verify PyPI legitimacy/maintenance/license, run `bandit` + `pip-audit` in CI, keep `.github/dependabot.yml` active for `pip` and `github-actions`, pin GitHub Actions to commit SHAs with `persist-credentials: false`, publish via PyPI OIDC Trusted Publishing (`publish.yml` with SHA-verified retries), and validate exact wheel/sdist file lists via `tests/test_release_artifacts.py`.
- **No Unsafe Execution:** Never invoke `shell=True`, `eval`, or `exec` in `src/messy_xlsx/`.

## High-Risk Change Gate (HITL)

- Changes touching OOXML/XML parsing, archive/stream boundaries, formula evaluation, new dependencies (`pyproject.toml`), build/release hooks (`hatch_build.py`), or governance/guardrail files (`/.github/`, `/scripts/check-harness.sh`, `**/AGENTS.md`, `**/CLAUDE.md`, `/SECURITY.md`, `/docs/SECURITY.md`) require explicit human maintainer review.

## Review Triggers

- Re-review before any minor/major release and whenever XML parsing, archive decompression, optional backends, or release workflows change.

## Related Documents

- Public vulnerability reporting policy: [SECURITY.md](../SECURITY.md)
- Active security & hardening risks: [docs/RISKS.md](RISKS.md)
- Architecture decisions: [ADR 0001](adr/0001-untrusted-ooxml-resource-and-xml-limits.md), [ADR 0002](adr/0002-optional-formulas-backend-policy.md)
