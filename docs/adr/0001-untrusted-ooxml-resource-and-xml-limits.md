# ADR 0001: Untrusted OOXML Resource, XML Security, and Grid Materialization Limits

- **Date:** `2026-12-26`
- **Status:** `Accepted`
- **Deciders:** `@ivan-loh` (human approver)
- **Supersedes / Superseded by:** `None`

## Context

`messy-xlsx` routinely parses untrusted spreadsheet uploads. The v0.13.0 security audit identified four Denial-of-Service / XML parsing hazards in the OOXML ingestion path:

1. **Unbounded grid materialization OOM (`xlsx_handler.py`):** A tiny malicious `.xlsx` containing one sparse cell at `XFD1048576` or a full-sheet `<mergeCell ref="A1:XFD1048576"/>` causes `_extend_rows()` / `_read_rows()` / `_apply_merges()` to allocate ~137 GB of Python lists — even when `merge_strategy="skip"`.
2. **Spoofable `ZipInfo.file_size` (`_excel_reader.py`, `_ooxml.py`):** Trusting the ZIP central-directory `file_size` header allows a crafted ZIP bomb to decompress gigabytes before Python enforces `_MAX_REPAIR_BYTES`.
3. **Quadratic ReDoS in XML repair (`_ooxml.py`):** `_ATTRIBUTE.finditer` rescans unquoted or pathological attributes quadratically on malformed tags.
4. **Raw `expat.ParserCreate` without DTD blocking (`_ooxml.py`):** `validate_worksheet()`, `_count_cache_rows()`, and `_repaired_xml()` create Expat parsers without forbidding `StartDoctypeDeclHandler` / `EntityDeclHandler`, allowing DTD/billion-laughs processing before `defusedxml` runs.

## Decision

Adopt a layered **smart-bounding + generous hard safety cap** posture for all OOXML parsing paths:

1. **Universal DTD / Entity Rejection:** Route all 7 `xml.parsers.expat.ParserCreate` call sites (`_ooxml.py`, `_window.py`, `structure_analyzer.py`) through a single helper that installs `StartDoctypeDeclHandler`, `EntityDeclHandler`, `UnparsedEntityDeclHandler`, and `NotationDeclHandler` raising `ValueError` (mapped to `FormatError`), AND switch `_worksheet.py` to `defusedxml.ElementTree.iterparse(..., forbid_dtd=True)` catching `DefusedXmlException` -> `FormatError`.
2. **Counting-Stream Decompression Cap:** Enforce `_MAX_REPAIR_BYTES` (`8 MiB`) by reading at most `_MAX_REPAIR_BYTES + 1` bytes via a chunked loop from `ZipExtFile` (never trusting spoofable `ZipInfo.file_size` alone) across `_ooxml.py` and `_excel_reader.py`, and guard `structure_analyzer._inspect_xml()` against spoofed-HUGE `file_size` and lowercase `[A-Za-z]` column coordinates.
3. **Linear-Time XML Repair:** Replace regex-based `_ATTRIBUTE.finditer` in `_ooxml._repair_tag()` with a single-pass linear byte scanner for tag attributes.
4. **Smart Bounding + Hard Grid Materialization Cap:**
   - Do **not** call `_extend_rows()` in `_apply_merges()` when `merge_strategy == "skip"`.
   - Enforce a generous hard cap of **`25_000_000` materialized cells** (`_MAX_GRID_CELLS = 25_000_000`) *before* Calamine Rust decoding (`_worksheet.calamine_sheet`, `_ooxml.validate_worksheet`) and across all Python grid allocators (`_batched_frame`, `_read_table`, `_native_rows`, `_read_rows`, `_extend_rows`, `_window._read_cells`), plus clamp hidden column `min` bounds to `>= 1`, raising a typed `FormatError` when exceeded (bounded `cell_range` window reads on sparse sheets continue to work cleanly via `_window.read_window` and `_read_rows`).

## Rationale & Alternatives Considered

- **Chosen (Smart bounding + 25M-cell safety cap + 8 MiB counting stream):** Protects every real-world legitimate workbook (e.g., 1,000,000 × 25 or 250,000 × 100 cells) while deterministically blocking sparse-coordinate and full-sheet-merge OOM bombs, ZIP bombs, DTD/XXE, and ReDoS with zero API breakage.
- **Rejected — Smart bounding without a hard cell cap:** Still vulnerable to a 2-cell sparse workbook at `A1` and `XFD1048576` when parsed without a `cell_range` (since dense DataFrame representation physically requires `1,048,576 × 16,384` cells).
- **Rejected — Strict low 5M-cell cap:** Risks breaking legitimate wide/tall analytical exports (e.g., 500k rows × 15 cols = 7.5M cells).

## Consequences

- **Positive:** Eliminates OOM, ZIP-bomb, ReDoS, and DTD/XXE DoS vectors across untrusted uploads while keeping all 63 committed corpus workbooks and normal large sheets unaffected.
- **Negative / tradeoffs:** Intentionally crafted or accidentally sparse full-sheet spreadsheets (>25M rectangular cells) without a `cell_range` will raise `FormatError` instead of exhausting host RAM.

## Revisit Trigger

Revisit if legitimate customer workloads routinely require single-sheet dense materializations exceeding 25M cells (at which point a configurable `max_cells` parameter on `SheetConfig` can be added backward-compatibly).
