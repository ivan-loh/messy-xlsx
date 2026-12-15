# Testing parser changes

Install the development and optional dependencies with `make install`, then
run `make test-contracts` while iterating. Run `make ci` before merging. The
full suite includes the workbook corpus, malformed inputs, export checks,
reader-specific tests and benchmarks. Use `make benchmark` to time readers
separately.

## What the checks cover

- [Public contracts](test_public_contracts.py) exercise imports, positional
  and keyword calls, indexing, visibility, error cells and table reads.
  Adding a new public export is allowed.
- [Upload compatibility](test_parsing/test_uploads.py) exercises downstream
  client calls, including the legacy raw handler, CSV delimiter overrides and
  normalization controls. These run without a checkout of the application.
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
  source bytes and reject extra entries. After `python -m build`, run
  `make test-artifacts` against a clean `dist/`. The build workflow performs
  the same check before publishing artifacts. Keep private inputs, filenames,
  output and local audit reports outside the source tree. Generate new
  workbooks with synthetic records in pytest temporary directories.
- [Export checks](test_bigquery_compatibility.py) cover portable column names,
  Arrow round trips and a local Parquet round trip. They require no cloud
  credentials and perform no live BigQuery uploads.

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
