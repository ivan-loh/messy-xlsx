# Parsing benchmarks

## Comparing upload, range and table reads

Run the following from the repository root with the development environment
active. The generator writes synthetic records to a temporary directory.

```bash
work=$(mktemp -d)
export PYTHONPATH="$PWD/src"
python benchmarks/generate.py "$work/three.xlsx"
python benchmarks/generate.py "$work/blocks.xlsx" --layout tables
python benchmarks/parse.py "$work/three.xlsx" --mode upload
python benchmarks/parse.py "$work/three.xlsx" --mode views
python benchmarks/parse.py "$work/blocks.xlsx" --mode tables
python benchmarks/parse.py tests/samples/sales_transactions.xlsx --mode range --cell-range A1:I21
python benchmarks/parse.py tests/samples/sales_transactions.xlsx --mode all
```

- `upload` makes the separate analysis, bulk, numbers-off and raw calls.
  `views` uses `MultiSheetParser.open_views()` to obtain the same three
  frames per sheet. Each benchmark keeps the normalized results and releases
  both previews as it goes. Compare their normalized digests. The tests also
  compare the other frames directly.
- `range` requires `--cell-range` and uses `auto_detect=False`. The first
  selected row supplies the labels. Simple rectangular previews validate
  the XML through the end of the sheet and construct only selected cells.
  Formula expressions, merges, hidden dimensions and large ranges can use
  the original streaming reader.
- `tables` calls `read_excel_tables()` and checks each frame in order.
  Eligible tables share the decoded sheet and an ordered row iterator.
  Workbooks that require XML-specific value or layout handling keep the
  full reader. This includes timestamps and durations where the stored
  fraction of a day determines rounding. Timing depends on the table count
  and workbook layout.

The JSON summary reports the median elapsed time, median peak RSS and largest
individual peak RSS across fresh processes. Set `--max-seconds` to check the
unrounded median time, and `--max-peak-mib` to check each worker. These optional
budgets can be combined. Record a baseline on the target machine before
choosing thresholds. Use the same files, Python interpreter and dependencies
on both sides. A fresh worker starts with an empty structure cache, while
the operating system may still cache file contents.

## Reference results for the 0.11.0 checkpoint

These measurements cover commit `f982b92`. Subsequent changes check the
entire worksheet XML for conflicting attributes and convert large rectangular
sheets in batches. Rerun the commands below to measure the current checkout.

Each cell gives the median elapsed seconds and median peak resident memory in
MiB over three fresh Python processes on Linux. The last two columns compare
0.11.0 with 0.10.0 on the same file. Speedup is the ratio of the elapsed times.

| Input and operation | 0.9.0 | 0.10.0 | 0.11.0 | Speedup | Peak memory saved |
| --- | ---: | ---: | ---: | ---: | ---: |
| Operations, 4,524 × 13, all sheets | 0.751 / 168 | 0.877 / 171 | 0.066 / 131 | 13.3× | 24% |
| Generated, 3 sheets of 5,000 × 8, all sheets | 6.094 / 191 | 6.168 / 195 | 0.125 / 135 | 49.2× | 31% |
| Sales, 100,000 × 9, all sheets | 12.762 / 567 | 14.922 / 590 | 0.945 / 224 | 15.8× | 62% |
| Customers, 50,000 × 9, single sheet | 9.029 / 370 | 4.596 / 393 | 0.480 / 187 | 9.6× | 52% |
| Generated, repeated reads for an upload preview | 22.942 / 190 | 12.439 / 194 | 0.350 / 134 | 35.6× | 31% |

The timer starts after imports. Peak RSS includes the interpreter, dependencies
and native allocations. Each worker starts with an empty in-process structure
cache. The operating system may have cached file contents. These are local
measurements. Different hardware, merged ranges, sparse data, formulas and
workbooks with many unique strings can produce different results.

The benchmark hashes the normalized frame names, column names, types and values
after measurement. All five hashes match 0.10.0. The sales date column is text
in 0.9.0 and a timestamp in 0.10.0 and 0.11.0. To preserve date strings in
multi-sheet reads, pass `normalize_dates=False`.

An additional comparison covered 131 frames from 57 workbooks in the test
corpus. Compared with 0.10.0, 112 matched exactly, three had type-only changes,
and twelve single-sheet reads preserved booleans or more precise floats.
Four multi-table reads retained late text inside date-like columns. Two of
these gained a row because a section title previously became null and was
dropped. The sample corpus cannot establish equivalence on every workbook.

## Reproduce on Linux or macOS

Run from a checkout with both release tags and the checkpoint. The older
versions require `fastexcel`. The following creates a temporary environment
and exports each revision without switching the working tree.

```bash
work=$(mktemp -d)
python3.11 -m venv "$work/venv"
python_bin="$work/venv/bin/python"
"$python_bin" -m pip install numpy==2.4.6 pandas==3.0.6 pyarrow==25.0.1 \
    openpyxl==3.1.5 python-calamine==0.10.0 fastexcel==0.21.0 defusedxml==0.7.1
"$python_bin" benchmarks/generate.py "$work/three.xlsx"

for tag in v0.9.0 v0.10.0 f982b92
do
    mkdir "$work/$tag"
    git archive "$tag" src | tar -x -C "$work/$tag"
done
for source_dir in "$work/v0.9.0/src" "$work/v0.10.0/src" "$work/f982b92/src" "$PWD/src"
do
    export PYTHONPATH="$source_dir"
    "$python_bin" benchmarks/parse.py tests/samples/job_operations.xlsx
    "$python_bin" benchmarks/parse.py "$work/three.xlsx"
    "$python_bin" benchmarks/parse.py tests/samples/sales_transactions.xlsx
    "$python_bin" benchmarks/parse.py tests/samples/customers.xlsx --mode single
    "$python_bin" benchmarks/parse.py "$work/three.xlsx" --mode upload
done
unset PYTHONPATH
```

The default mode calls `read_all_sheets()`. Single mode calls `read_excel()`.
Upload mode runs analysis, reads all sheets, then requests each selected sheet
with number normalization disabled and once through the raw handler. It
includes only library work. It omits application code, JSON serialization and
database writes. The raw and numbers-off reads are checked for presence. The
hash covers the main normalized result. Use `--runs` to change the sample count.

### Check a memory budget

Set `--max-peak-mib` to a positive, finite number to check the peak RSS of
each worker. The following example allows up to 256 MiB per process.

```bash
PYTHONPATH=src "$python_bin" benchmarks/parse.py "$work/three.xlsx" --max-peak-mib 256
```

The benchmark finishes all runs and prints the usual JSON summary, where
`peak_mib` is the rounded median. If any unrounded peak exceeds the limit,
the benchmark reports the highest peak and the limit on stderr and exits
with status 1. This check runs after measurement and does not cap allocations.
By default there is no memory limit.

## Lessons from related readers

- [Calamine's Python binding](https://github.com/dimastbk/python-calamine/blob/v0.10.0/src/types/sheet.rs#L122-L216)
  owns the decoded cell range independently of the file. The analyzer can pass it
  to the reader once per sheet. For data starting away from A1, restoring the
  offset in Python avoids constructing a second native rectangle.
- [DuckDB's dialect detection](https://duckdb.org/docs/2.0/data/csv/auto_detection#dialect-detection)
  and [CleverCSV's consistency scoring](https://clevercsv.readthedocs.io/en/latest/source/clevercsv.html#module-clevercsv.consistency)
  informed the CSV detector. It compares logical record widths and uses intact
  numbers to break ties, so a quoted comma or a decimal comma carries less weight.
- [Polars schema overrides](https://docs.pola.rs/api/python/stable/reference/api/polars.read_csv.html)
  and [pandas column dtypes](https://pandas.pydata.org/docs/reference/api/pandas.read_csv.html)
  let callers protect specific text columns before inference. This prevents
  losing padded IDs while letting unrelated numeric columns use native types.
  [Arrow's streaming CSV reader](https://arrow.apache.org/docs/python/csv.html#incremental-reading)
  fixes types after the first block. In an isolated 250,000-row CSV experiment
  it was faster but used more peak memory than selective pandas dtypes.
- [Openpyxl's worksheet dimension guidance](https://openpyxl.readthedocs.io/en/stable/optimized.html#worksheet-dimensions)
  explains why some producer-supplied ranges are unreliable. The metadata
  reader now checks for distant coordinates during its XML scan. For very
  sparse sheets, use `auto_detect=False` and a bounded `cell_range` to avoid
  allocating a dense output grid.
- A prototype based on [DuckDB's resolution of shared strings in headers](https://github.com/duckdb/duckdb-excel/blob/main/src/excel/xlsx/read_xlsx.cpp#L225-L259)
  read 20 rows in about 5 ms on the sales and customers files. This remains
  experimental. A prefix can miss columns first populated later in a file and
  merge definitions stored after the data. The production reader preserves
  full-sheet semantics.
