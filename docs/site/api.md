# API Reference

## Core workbook

::: messy_xlsx.workbook.MessyWorkbook
    options:
      members:
        - __init__
        - to_dataframe
        - to_dataframes
        - get_sheet
        - get_structure
        - get_cell
        - get_cell_by_ref
        - sheet_names
        - format_type
        - file_path
        - source
        - close

## Sheet and table access

For XLSX files with a missing or unreadable `[Content_Types].xml`, the reader
can recover workbook and shared-string references from the package links.
Recovery requires a single workbook, distinct worksheet names and targets,
and consistent links to styles and shared strings. Ambiguous links or missing
required parts prevent recovery. The reader does not write a repaired copy
or modify the input.

`MessyWorkbook.get_sheet()` returns a `MessySheet`. Detected tables are exposed
as `MessyTable` objects through `MessySheet.tables`. Each table uses its own
detected header. Its `row_count` counts physical rows after that header,
including hidden and blank rows within the table. Normalization and visibility
settings can reduce the number of rows returned by `to_dataframe()`.

For a manual table read, `skip_rows` starts at the beginning of that table.
It counts visible rows unless `include_hidden=True`. Skipping the entire
table raises `StructureError`. A configuration passed to `table.to_dataframe()`
can be reused on another table.

::: messy_xlsx.sheet.MessySheet
    options:
      members:
        - name
        - structure
        - tables
        - has_multiple_tables
        - to_dataframe
        - get_cell
        - iter_rows
        - __getitem__

::: messy_xlsx.sheet.MessyTable
    options:
      members:
        - start_row
        - end_row
        - row_count
        - column_count
        - to_dataframe

## Convenience functions

With automatic structure detection, a direct read selects the first table.
If an inferred break leaves it without records, the reader can select a later
section or retry without the inferred footer. An explicit footer, cell range
or row filter still applies. Use `read_excel_tables()` to inspect each
detected section separately.

::: messy_xlsx.read_excel

::: messy_xlsx.read_excel_tables

::: messy_xlsx.analyze_structure

## Multi-sheet API

`SheetInfo.header_row` and the `header_row` argument to
`MultiSheetParser.read_raw_sheet()` are zero-based. Worksheet coordinates
and `StructureInfo.header_row` are one-based. Bulk selection filters leave
the detected header available for an explicit `parse_sheet()` call.

`SheetInfo.header_rows` is the number of label rows. For a numeric list
without a label it is zero and `header_row` points to the first record.
Pass both fields to `read_raw_sheet()`. Its default is one label row.
Raw previews of delimited exports retain duplicate column names, blank
records, leading zeros and literal null-like strings. Empty fields are
missing values. Quoted newlines belong to the enclosing record.

`analyze_excel()` reports sheet-level format and structure errors in
`skip_reason` and continues inspecting other sheets. A workbook that cannot
be opened still raises. `read_all_sheets()` and `parse_all()` raise on a
selected sheet that fails to parse. Restrict `sheets` to read a known subset.
For partial results across a workbook, use
`MessyWorkbook.to_dataframes(include_errors=True)`.

Bulk reads include hidden rows and columns, exclude pivots by default, and
retain all sections below the header. The default minimum size is two rows
and one column. A sheet with only column labels has no data rows.
`min_cols=2` restores the earlier width threshold. Leading blank rows
contribute to the source offset even beyond the header scan window.

`read_all_sheets()` and `MultiSheetOptions` accept the same
[type hints](configuration.md#identifiers-and-type-hints) as `read_excel()`.
For example, `read_all_sheets("orders.xlsx", type_hints={"order_id": "TEXT"})`
applies the hint on every selected sheet that has the column. Raw previews
retain the original cells.

Pivot detection considers headings, stacked measures and Excel pivot
relationships. A pivot phrase in an ordinary detail cell alone does not
exclude that sheet. To include summaries, pass `skip_pivots=False`.

Use `MultiSheetParser.open_views()` to obtain several views in one operation.
The context manager yields an iterator in workbook order. The `sheets` option
limits the names considered. Filtered, skipped and empty results contain
`info` and have `None` for the three frame fields. Errors on selected sheets
propagate during iteration. Leaving the context releases the reader even
when iteration stops early.

- `normalized` follows the parser's bulk options.
- `numbers_off` applies the same options with number normalization disabled.
- `raw` follows `read_raw_sheet()` with the detected label offset and count.

XLSX and XLSM share the initial data read. Delimited exports can require
separate reads because inference happens while tokenizing the file.
The views remain usable after closing the context. To bound memory usage,
consume each sheet before moving on to the next one.

::: messy_xlsx.read_all_sheets

::: messy_xlsx.analyze_excel

::: messy_xlsx.MultiSheetParser

::: messy_xlsx.MultiSheetOptions

## Formula diagnostics

`formula_cache_counts(file_path, sheets=None)` scans saved OOXML formula results
without evaluating expressions. It accepts a path or binary stream and returns
a mapping from sheet name to the counts of rows with saved and missing results.
A row with both contributes once to each count. A saved zero counts as present.
A sheet selection avoids reading unrelated worksheet XML.

::: messy_xlsx.formula_cache_counts

## Configuration

::: messy_xlsx.SheetConfig

::: messy_xlsx.FormulaConfig

## Models

::: messy_xlsx.StructureInfo

::: messy_xlsx.models.TableInfo

::: messy_xlsx.FormatInfo

::: messy_xlsx.CellValue

::: messy_xlsx.SheetError

::: messy_xlsx.SheetInfo

::: messy_xlsx.SheetViews

## Enums

::: messy_xlsx.MergeStrategy

::: messy_xlsx.HeaderDetectionMode

::: messy_xlsx.HeaderFallback

::: messy_xlsx.DataType

::: messy_xlsx.FormatType

::: messy_xlsx.FormulaEvaluationMode

::: messy_xlsx.CircularRefStrategy

## Utilities

### `sanitize_column_name(name, max_length=300)`

Sanitizes any value into a lowercase, BigQuery-compatible column name. It is
available directly from `messy_xlsx`. The default fallback for an empty or
null-like header is `"unnamed"`. A custom `max_length` applies to fallback
names too. Zero or negative limits raise `ValueError`.

```python
from messy_xlsx import sanitize_column_name

assert sanitize_column_name("Order Total ($)") == "order_total"
```

## Exceptions

All library exceptions derive from `MessyXlsxError`.

::: messy_xlsx.MessyXlsxError

::: messy_xlsx.FileError

::: messy_xlsx.FormatError

::: messy_xlsx.StructureError

::: messy_xlsx.NormalizationError

::: messy_xlsx.FormulaError

::: messy_xlsx.CircularReferenceError

::: messy_xlsx.UnsupportedFunctionError
