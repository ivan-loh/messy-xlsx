# Testing parser changes

Install the development and optional dependencies with `make install`, then
run `make test-contracts` while iterating. Run `make ci` and
`make test-release-parity` before merging. The
full suite includes the workbook corpus, malformed inputs, export checks,
reader-specific tests and benchmarks. Use `make benchmark` to time readers
separately.

## What the checks cover

- [Public contracts](test_public_contracts.py) exercise imports, positional
  and keyword calls, indexing, visibility, error cells and table reads.
  [API compatibility](test_api_compatibility.py) checks that calls supported
  by 0.11.0 still bind to the same parameters, with the same defaults,
  enum values and public properties. New exports and compatible optional
  arguments are allowed.
- [Normalization](test_normalization/test_output_contracts.py) compares
  generated CSV and XLSX records with the original typed rows. It varies
  column order, number conventions, dates, text hints and missing cells.
  [Formula results](test_parsing/test_formula_contracts.py) use hand-written
  worksheet XML to distinguish saved text from errors, zero from an absent
  value, and shared expressions from their per-cell results.
- [Upload compatibility](test_parsing/test_uploads.py) exercises downstream
  client calls, including the legacy raw handler, CSV delimiter overrides and
  normalization controls. These run without a checkout of the application.
- [Combined views](test_parsing/test_sheet_views.py) compare all three frames
  to the separate APIs, check mutation isolation and count native opens,
  sheet decodes and frame conversions. [Range projection](test_parsing/test_range_projection.py)
  checks selected cells against complete XML reads, counts materialized cells
  and shared strings, and verifies that eligible tables share one iterator.
- [Generated workbooks](test_property_based/test_hypothesis.py) compare values
  and coordinates to the data written by the test. Related tests vary table
  offsets, merged ranges, headings, delimiters, dates, amounts and nulls.
  For exact whitespace checks, the writer explicitly marks the text as
  significant in the workbook XML.
- [Corpus checks](test_samples.py) collect every workbook in the sample,
  messy, parseable and borderline directories. They verify workbook order
  against XML, parse every sheet and compare up to the first 12 raw rows per
  sheet against openpyxl. Damaged workbook or sheet data must produce a
  structured error. If only a manifest is broken, the test replaces just that
  part in a temporary copy and compares all original cells with openpyxl.
- [Recovery checks](test_parsing/test_workbook_recovery.py) vary XML attributes,
  formula caches, list offsets and text delimiters. [Table selection checks](test_configurations/test_empty_recovery.py)
  verify record values, visibility and section boundaries even after padding.
- [Bulk fidelity](test_parsing/test_bulk_fidelity.py) checks actual ordered
  records, types and labels against generated inputs. It covers headerless
  lists, pivots, quoted text exports, raw previews and per-sheet errors.
  [Header selection](test_configurations/test_header_visibility.py) varies
  offsets, visibility and record order across direct and table reads.
- [Worksheet validation](test_parsing/test_ooxml_validation.py) moves the same
  malformed cell inside and beyond the sample. Recovery must keep all values
  in order. Conflicting data attributes must raise a typed error.
- [Batched reads](test_parsing/test_xlsx_batches.py) count live Python rows
  while parsing and compare late type changes with whole-column inference.
  For a separate process RSS check, use the benchmark's optional
  [memory budget](../benchmarks/README.md#check-a-memory-budget).
- [Release checks](test_release_artifacts.py) compare package files with their
  source bytes and reject extra entries, including local ignore files.
  After `python -m build`, run
  `make test-artifacts` against a clean `dist/`. The build workflow performs
  the same check before publishing artifacts. Keep private inputs, filenames,
  output and local audit reports outside the source tree. Generate new
  workbooks with synthetic records in pytest temporary directories.
- [Export checks](test_bigquery_compatibility.py) cover portable column names,
  Arrow round trips and a local Parquet round trip. They require no cloud
  credentials and perform no live BigQuery uploads.

## Comparing with the published reader

[Manifest recovery tests](test_parsing/test_manifest_recovery.py) compare
damaged archives with their intact originals. They exercise shared and inline
strings, date styles, hidden rows and multiple worksheets. Unresolved or
ambiguous package links must still fail.

`make test-release-parity` runs the current source and the local `v0.13.0`
tag in separate Python processes with the same dependencies. Both read
temporary copies of the XLSX fixtures committed under `tests/` at `HEAD`.
Staged, modified and untracked workbook contents are excluded. A checkout
without the tag can use the published wheel, as the Linux CI job does.

```bash
python tests/test_release_parity.py --wheel /path/to/messy_xlsx-0.13.0-py3-none-any.whl
```

The [comparison](test_release_parity.py) verifies the wheel's SHA-256
before importing it. It checks sheet order, structure, table selection,
formula cache counts, typed errors and complete DataFrames from direct,
bulk, table and preview reads. It reports case numbers, operations and
changed fields. The case number is the zero-based position in the Git
archive. Output fingerprints live only in the temporary directory.

When a normalized column differs from `v0.13.0`, the comparison only accepts
the change if it independently proves from the raw unnormalized cells and
header semantics that `v0.13.0` either corrupted non-date integers into
1900s Excel serial dates or failed to parse a named datetime column — never
by hardcoding filenames or case numbers.

Investigate each difference against the workbook and the documented API.
For an intentional change, add an independent synthetic regression test
that states the expected result. Review the behavior change before updating
the reference tag, wheel hash and CI download together. Keep fixtures free
of private inputs and avoid exceptions based on filenames or case numbers.

## Reproducing a generated failure

Run the failing node with the seed from your run. For example,

```bash
python -m pytest -m contract --hypothesis-seed=12345 --benchmark-disable
```

Hypothesis also replays locally saved failures. Keep a minimal failing input
as an explicit example alongside the generator. Vary unrelated details such
as sheet names, row offsets or column order to check that the fix generalizes.
When a behavior is ambiguous, set the relevant options explicitly and check
both the default and the override.
