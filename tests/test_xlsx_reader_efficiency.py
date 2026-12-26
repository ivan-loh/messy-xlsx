"""Native XLSX reads, streaming fallback and row/column boundary contracts."""

import io
from datetime import datetime, time
from zipfile import ZipFile

import openpyxl
import pandas as pd
import pytest
from hypothesis import example, given, settings
from hypothesis import strategies as st
from openpyxl.utils import get_column_letter

from messy_xlsx.exceptions import FormatError
from messy_xlsx.parsing import ParseOptions, XLSXHandler

pytestmark = pytest.mark.contract


def _save(workbook):
    result = io.BytesIO()
    workbook.save(result)
    workbook.close()
    result.seek(7)
    return result


@pytest.mark.parametrize("strategy", ["fill", "skip"])
def test_native_values_survive_mixed_columns_and_offset_headers(strategy, monkeypatch):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append([])
    sheet.append([None, "Code", "Count", "Mixed", "Date", "Cutoff", "Bool", "Note"])
    sheet.append([None, "001", 2, 1, datetime(2026, 4, 1), time(7, 30), False, "ok"])
    sheet.append([None, "002", 3, "A", datetime(2026, 4, 2, 14), None, True, "unknown"])
    source = _save(workbook)

    def no_fallback(*args, **kwargs):
        pytest.fail("ordinary cached values should not load an openpyxl workbook")

    monkeypatch.setattr("messy_xlsx.parsing.xlsx_handler.load_workbook", no_fallback)
    frame = XLSXHandler().parse(
        source, "Sheet", ParseOptions(merge_strategy=strategy, skip_rows=1, na_values=["unknown"])
    )
    assert list(frame.columns) == [
        "col_0",
        "Code",
        "Count",
        "Mixed",
        "Date",
        "Cutoff",
        "Bool",
        "Note",
    ]
    assert frame["Code"].tolist() == ["001", "002"]
    assert frame["Count"].tolist() == [2, 3]
    assert frame["Mixed"].tolist() == [1, "A"]
    assert frame["Date"].tolist() == [datetime(2026, 4, 1), datetime(2026, 4, 2, 14)]
    assert frame["Cutoff"].iloc[0] == time(7, 30)
    assert pd.isna(frame["Cutoff"].iloc[1])
    assert frame["col_0"].isna().all()
    assert frame["Bool"].tolist() == [False, True]
    assert frame["Note"].iloc[0] == "ok"
    assert pd.isna(frame["Note"].iloc[1])
    assert source.tell() == 7 and not source.closed


@pytest.mark.parametrize("number", [2**53 + 1, -(2**53 + 5), 2**63 - 1, 2**63 + 3])
def test_xml_integers_are_not_rounded_even_when_column_contains_blanks(number):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append(["Key", "Name"])
    sheet.append([1234567, "alpha"])
    sheet.append([None, "beta"])
    source = _save(workbook)
    modified = io.BytesIO()
    # openpyxl rounds large integers on write, so use the XML literal directly.
    with ZipFile(source) as original, ZipFile(modified, "w") as destination:
        for item in original.infolist():
            xml = original.read(item)
            if item.filename == "xl/worksheets/sheet1.xml":
                xml = xml.replace(b"<v>1234567</v>", f"<v>{number}</v>".encode())
            destination.writestr(item, xml)

    frame = XLSXHandler().parse(modified, "Sheet", ParseOptions())
    assert int(frame["Key"].iloc[0]) == number
    assert pd.isna(frame["Key"].iloc[1])
    assert frame["Name"].tolist() == ["alpha", "beta"]


@pytest.mark.parametrize("limit", [0, 1, 2])
def test_max_rows_is_applied_after_visible_header_and_footer(limit):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet["C2"] = "Header"
    sheet["C3"] = 10
    sheet["C4"] = 20
    sheet["C5"] = 30
    options = ParseOptions(skip_rows=1, skip_footer=1, max_rows=limit)
    frame = XLSXHandler().parse(_save(workbook), "Sheet", options)
    assert list(frame.columns) == ["col_0", "col_1", "Header"]
    assert list(frame["Header"]) == [10, 20][:limit]


@pytest.mark.parametrize(("top", "left"), [(4, 1), (1, 3), (4, 3)])
def test_full_and_bounded_native_reads_keep_leading_blank_rows_and_columns(top, left):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.cell(top, left).value = "item"
    sheet.cell(top + 1, left + 1).value = 19
    source = _save(workbook)

    handler = XLSXHandler()
    full = handler.parse(source, "Sheet", ParseOptions(header_rows=0))
    limited = handler.parse(source, "Sheet", ParseOptions(header_rows=0, max_rows=top))
    assert full.shape == (top + 1, left + 1)
    assert full.iloc[: top - 1].isna().all().all()
    assert full.iloc[:, : left - 1].isna().all().all()
    assert full.iloc[top - 1, left - 1] == "item"
    assert full.iloc[top, left] == 19
    pd.testing.assert_frame_equal(limited.isna(), full.iloc[:top].isna())
    assert limited.iloc[top - 1, left - 1] == "item"


@pytest.mark.parametrize("strategy", ["fill", "first_only", "skip"])
def test_merges_can_extend_past_last_value_and_cross_selection(strategy):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet["B2"] = "region"
    sheet.merge_cells("B2:D4")
    source = _save(workbook)

    frame = XLSXHandler().parse(
        source, "Sheet", ParseOptions(header_rows=0, merge_strategy=strategy)
    )
    assert frame.shape == ((2, 2) if strategy == "skip" else (4, 4))
    assert frame.iloc[1, 1] == "region"
    options = ParseOptions(cell_range="C3:D4", header_rows=0, merge_strategy=strategy)
    inside = XLSXHandler().parse(source, "Sheet", options)
    assert inside.shape == (2, 2)
    if strategy == "fill":
        assert inside.eq("region").all().all()
        assert frame.iloc[-1, -1] == "region"
    elif strategy == "first_only":
        assert inside.isna().all().all()
        assert pd.isna(frame.iloc[-1, -1])
    else:
        assert inside.isna().all().all()
        assert frame.iloc[-1, -1] == "region"


def test_sparse_range_reads_only_window_and_skips_grouped_hidden_columns(monkeypatch):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append(["Region", "A", "B", "C", "Total"])
    sheet.append(["East", 1, 2, 3, "=SUM(B2:D2)"])
    sheet.append(["West", 4, 5, 6, "=SUM(B3:D3)"])
    sheet.column_dimensions.group("B", "D", hidden=True)
    sheet.row_dimensions[2].hidden = True
    sheet["XFD1048576"] = "outside"
    source = _save(workbook)

    from messy_xlsx.parsing.xlsx_handler import load_workbook as load

    def read_only(*args, **kwargs):
        assert kwargs["read_only"] is True
        return load(*args, **kwargs)

    monkeypatch.setattr("messy_xlsx.parsing.xlsx_handler.load_workbook", read_only)
    options = ParseOptions(cell_range="A1:E3", ignore_hidden=True, data_only=False)
    frame = XLSXHandler().parse(source, "Sheet", options)
    assert list(frame.columns) == ["Region", "Total"]
    assert frame.iloc[0].tolist() == ["West", "=SUM(B3:D3)"]
    assert len(frame) == 1
    assert source.tell() == 7 and not source.closed


def test_single_cell_and_invalid_coordinates():
    workbook = openpyxl.Workbook()
    workbook.active["C4"] = 13
    source = _save(workbook)
    handler = XLSXHandler()
    frame = handler.parse(source, "Sheet", ParseOptions(cell_range="C4", header_rows=0))
    assert frame.shape == (1, 1) and frame.iloc[0, 0] == 13
    for selection in ("A0", "B2:A1", "XFE1", "A1048577"):
        with pytest.raises(FormatError, match="Invalid cell range"):
            handler.parse(source, "Sheet", ParseOptions(cell_range=selection))
    assert source.tell() == 7 and not source.closed


@settings(max_examples=28, deadline=None)
@given(
    records=st.lists(
        st.tuples(
            st.integers(0, 9999),
            st.integers(-10000, 10000),
            st.booleans(),
            st.one_of(
                st.none(),
                st.integers(-30, 30),
                st.text(alphabet="abcXé東京 0", min_size=1, max_size=8),
            ),
            st.sampled_from(["NA", "?", "ok", "unknown"]),
        ),
        min_size=2,
        max_size=10,
    ),
    left=st.integers(0, 6),
    top=st.integers(0, 5),
    footer=st.integers(0, 2),
    limit=st.one_of(st.none(), st.integers(0, 12)),
)
@example(
    records=[(1, 2, False, None, "NA"), (2, 3, True, " ", "ok")],
    left=0,
    top=0,
    footer=0,
    limit=None,
)
def test_offset_tables_match_input_across_reader_modes(
    literal_workbook, records, left, top, footer, limit
):
    """Visibility filtering has no effect on an entirely visible worksheet."""
    headers = ["ID", "Amount", "Active", "混合", "Status"]
    rows = [[] for _ in range(top)]
    rows.append([None] * left + headers)
    expected = []
    for code, value, active, mixed, status in records:
        row = [None] * left + [f"{code:06d}", value + 0.125, active, mixed]
        rows.append([*row, status])
        expected.append([*row, None if status in ("?", "unknown") else status])
    for _ in range(footer):
        rows.append([None] * left + ["end"])
    source = literal_workbook(rows, position=7)

    columns = [f"col_{i}" for i in range(left)] + headers
    reference = pd.DataFrame(expected[:limit], columns=columns)
    for ignore_hidden in (False, True):
        options = ParseOptions(
            skip_rows=top,
            skip_footer=footer,
            max_rows=limit,
            na_values=["?", "unknown"],
            ignore_hidden=ignore_hidden,
        )
        actual = XLSXHandler().parse(source, "Sheet", options)
        pd.testing.assert_frame_equal(actual, reference, check_exact=True)
        assert not source.closed and source.tell() == 7


@settings(max_examples=28, deadline=None)
@given(
    top=st.integers(1, 5),
    left=st.integers(1, 30),
    height=st.integers(2, 6),
    width=st.integers(2, 6),
    strategy=st.sampled_from(["fill", "first_only", "skip"]),
    data=st.data(),
)
def test_merge_windows_match_physical_grid(top, left, height, width, strategy, data):
    """Merges resolve before slicing a range and removing hidden coordinates."""
    bottom, right = top + height - 1, left + width - 1
    first_row = data.draw(st.integers(top, bottom), label="first row")
    first_col = data.draw(st.integers(left, right), label="first column")
    hidden_row = data.draw(st.integers(top, bottom), label="hidden row")
    hidden_col = data.draw(st.integers(left, right - 1), label="hidden column")

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    rows = range(1, bottom + 3)
    cols = range(1, right + 3)
    for row in rows:
        sheet.append([f"R{row}C{col}" for col in cols])
    sheet.merge_cells(start_row=top, start_column=left, end_row=bottom, end_column=right)
    sheet.row_dimensions[hidden_row].hidden = True
    sheet.column_dimensions.group(
        get_column_letter(hidden_col), get_column_letter(hidden_col + 1), hidden=True
    )
    source = _save(workbook)

    def expected_cell(row, col):
        if top <= row <= bottom and left <= col <= right:
            if strategy == "fill" or (row, col) == (top, left):
                return f"R{top}C{left}"
            return None
        return f"R{row}C{col}"

    selection = (
        f"{get_column_letter(first_col)}{first_row}:{get_column_letter(right + 2)}{bottom + 2}"
    )
    for cell_range, visible_rows, visible_cols in [
        (None, rows, cols),
        (
            selection,
            [r for r in rows if r >= first_row and r != hidden_row],
            [c for c in cols if c >= first_col and c not in (hidden_col, hidden_col + 1)],
        ),
    ]:
        options = ParseOptions(
            header_rows=0,
            merge_strategy=strategy,
            cell_range=cell_range,
            ignore_hidden=cell_range is not None,
        )
        actual = XLSXHandler().parse(source, "Sheet", options)
        expected = pd.DataFrame(
            [[expected_cell(r, c) for c in visible_cols] for r in visible_rows],
            columns=[f"col_{i}" for i in range(len(visible_cols))],
        )
        pd.testing.assert_frame_equal(actual, expected, check_exact=True)


@pytest.mark.parametrize("include_hidden", [True, False])
def test_normalized_whitespace_only_cells_are_missing_with_either_reader(include_hidden):
    """Some writers omit xml:space for whitespace-only values."""
    from messy_xlsx import MessyWorkbook, SheetConfig

    workbook = openpyxl.Workbook()
    for row in [["Key", "Value"], [1, " "], [2, "\t"], [3, " x "]]:
        workbook.active.append(row)
    with MessyWorkbook(_save(workbook)) as book:
        frame = book.to_dataframe(
            config=SheetConfig(auto_detect=False, include_hidden=include_hidden)
        )
    assert frame["key"].tolist() == [1, 2, 3]
    assert frame["value"].isna().tolist() == [True, True, False]
    assert frame["value"].iat[2] == "x"
