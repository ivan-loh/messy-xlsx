"""Public contracts for workbooks with irregular structure or producer metadata."""

from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

import openpyxl
import pandas as pd
import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

from messy_xlsx import (
    FormatError,
    MessyWorkbook,
    MultiSheetParser,
    StructureError,
    analyze_excel,
    formula_cache_counts,
    read_all_sheets,
    read_excel,
    read_excel_tables,
)

pytestmark = pytest.mark.contract


def _rewrite(path, replacements):
    """Edit a generated OOXML part without relying on reader internals."""
    before = BytesIO(path.read_bytes())
    with ZipFile(before) as old, ZipFile(path, "w", compression=ZIP_DEFLATED) as new:
        for part in old.namelist():
            data = old.read(part)
            for anchor, update in replacements.get(part, ()):
                assert anchor in data
                data = data.replace(anchor, update, 1)
            new.writestr(part, data)


def test_workbook_document_type_is_rejected_without_modifying_the_input(tmp_path):
    path = tmp_path / "generated.xlsx"
    book = openpyxl.Workbook()
    book.active.append(["Item", "Units"])
    book.active.append(["A", 3])
    book.save(path)
    book.close()
    assert formula_cache_counts(path) == {"Sheet": (0, 0)}
    _rewrite(path, {"xl/workbook.xml": [(b"<workbook ", b"<!DOCTYPE workbook><workbook ")]})
    original = path.read_bytes()
    with pytest.raises(FormatError):
        formula_cache_counts(path)
    with pytest.raises(StructureError):
        read_excel(path)
    assert path.read_bytes() == original


@pytest.mark.parametrize(
    ("part", "anchor", "replacement"),
    [
        ("sheet", b"<sheetView ", b'<sheetView showGridLines="0" showGridLines="1" '),
        ("sheet", b"<sheetViews>", b'<sheetView zoomScale="85"s>'),
        ("sheet", b"</worksheet>", b'<pageSetup scale="75" scale="90"/></worksheet>'),
        ("sheet", b'r="B2" t="n"', b'r="B2" t="n" t="n"'),
        ("book", b'state="visible"', b'state="visible" state="visible"'),
    ],
)
def test_non_data_xml_defects_preserve_cells_visibility_and_input(
    tmp_path, part, anchor, replacement
):
    path = tmp_path / "generated.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["Key", "Units", "Hidden"])
    sheet.append(["alpha", 23, 91])
    sheet.append(["beta", -8, 92])
    sheet.append(["gamma", 0, 93])
    sheet.row_dimensions[3].hidden = True
    sheet.column_dimensions["C"].hidden = True
    book.save(path)
    book.close()
    member = "xl/worksheets/sheet1.xml" if part == "sheet" else "xl/workbook.xml"
    _rewrite(path, {member: [(anchor, replacement)]})
    original = path.read_bytes()
    with BytesIO(original) as stream:
        stream.seek(6)
        with MessyWorkbook(stream) as reader:
            assert reader.to_dataframe().to_dict("list") == {
                "key": ["alpha", "gamma"],
                "units": [23, 0],
            }
        assert stream.tell() == 6
    assert read_all_sheets(path)["Sheet"].to_dict("list") == {
        "key": ["alpha", "beta", "gamma"],
        "units": [23, -8, 0],
        "hidden": [91, 92, 93],
    }
    assert formula_cache_counts(path) == {"Sheet": (0, 0)}
    assert path.read_bytes() == original


@pytest.mark.parametrize("state", ["visible", "hidden"])
def test_duplicate_visibility_keeps_ranges_and_tables_readable(tmp_path, state):
    path = tmp_path / "generated.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["Key", "Units", "Other"])
    for n in range(1, 7):
        sheet.append([f"entry-{n}", n, 2 * n])
    sheet.row_dimensions[3].hidden = True
    book.save(path)
    book.close()
    config = {"auto_detect": False, "cell_range": "A1:B7"}
    preview = read_excel(path, **config)
    (table,) = read_excel_tables(path)
    states = f'state="visible" state="{state}"'.encode()
    _rewrite(path, {"xl/workbook.xml": [(b'state="visible"', states)]})
    original = path.read_bytes()
    with BytesIO(original) as stream:
        stream.seek(6)
        pd.testing.assert_frame_equal(read_excel(stream, **config), preview, check_exact=True)
        (actual,) = read_excel_tables(stream)
        pd.testing.assert_frame_equal(actual, table, check_exact=True)
        assert stream.tell() == 6
        assert stream.getvalue() == original
    pd.testing.assert_frame_equal(read_excel(path, **config), preview, check_exact=True)
    assert path.read_bytes() == original


def test_conflicting_workbook_sheet_ids_are_not_guessed(tmp_path):
    path = tmp_path / "ambiguous.xlsx"
    book = openpyxl.Workbook()
    book.active.append(["Key", "Units"])
    book.active.append(["alpha", 9])
    book.save(path)
    book.close()
    _rewrite(path, {"xl/workbook.xml": [(b'sheetId="1"', b'sheetId="1" sheetId="2"')]})
    with pytest.raises((FormatError, StructureError)):
        read_excel(path, auto_detect=False, cell_range="A1:B2")
    with pytest.raises((FormatError, StructureError)):
        read_excel_tables(path)


def test_conflicting_cell_attributes_are_not_silently_repaired(tmp_path):
    path = tmp_path / "ambiguous.xlsx"
    book = openpyxl.Workbook()
    book.active.append(["Column", "Qty"])
    book.active.append(["item", 1])
    book.save(path)
    book.close()
    _rewrite(path, {"xl/worksheets/sheet1.xml": [(b'r="B2" t="n"', b'r="B2" t="n" t="b"')]})
    with pytest.raises(StructureError):
        read_excel(path)
    (info,) = analyze_excel(path)
    assert info.skip_reason.startswith("Parse error")


@pytest.mark.parametrize("offset", [0, 3, 19])
def test_one_column_list_preserves_record_order_and_explicit_threshold(tmp_path, offset):
    path = tmp_path / "generated.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    values = ["café", "Reference_code", "code_1", "name", "n/a-free"]
    for row, name in enumerate(["Tag", *values], offset + 1):
        sheet.cell(row, 3, name)
    book.save(path)
    book.close()
    (info,) = analyze_excel(path)
    assert info.col_count == 1 and not info.skip_reason
    assert info.header_row == offset
    frame = read_all_sheets(path)["Sheet"]
    assert frame.to_dict("list") == {"tag": values}
    assert read_all_sheets(path, min_cols=2) == {}
    assert read_all_sheets(path, header_scan_rows=offset + 1)["Sheet"].to_dict("list") == {
        "tag": values
    }


@pytest.mark.parametrize("rows", [2, 5, 8])
def test_trailing_text_is_not_a_header_that_consumes_all_records(tmp_path, rows):
    path = tmp_path / "notes.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["Item label", "Unit label"])
    values = [(f"left {i}", f"right {i}") for i in range(rows)]
    values.append(("final_id", "final_name"))
    for pair in values:
        sheet.append(pair)
    book.save(path)
    book.close()
    (info,) = analyze_excel(path)
    assert info.header_row == 0
    assert list(read_all_sheets(path)["Sheet"].itertuples(index=False, name=None)) == values


def test_merged_rows_fit_within_reported_source_extent(tmp_path):
    path = tmp_path / "merged.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["Group", "Measure"])
    sheet.append(["north", 2])
    sheet.merge_cells("A2:A6")
    book.save(path)
    book.close()
    (info,) = analyze_excel(path)
    frame = read_all_sheets(path)["Sheet"]
    assert info.row_count == 6
    assert len(frame) == info.row_count - info.header_row - 1
    assert frame["col_group"].tolist() == ["north"] * 5


@pytest.mark.parametrize("ext", ["xls", "xlsx"])
@pytest.mark.parametrize("delimiter", [",", ";", "|", "\t"])
def test_text_table_with_excel_suffix_requires_consistent_structure(tmp_path, ext, delimiter):
    path = tmp_path / f"table.{ext}"
    values = [("key", "item count"), ("orchid", "2"), ("iris", "7")]
    path.write_text("\n".join(delimiter.join(row) for row in values), encoding="utf-8")
    expected = {"key": ["orchid", "iris"], "item_count": [2, 7]}
    assert read_excel(path).to_dict("list") == expected
    reader = MultiSheetParser(path)
    (info,) = reader.analyze_sheets()
    assert (info.row_count, info.col_count, info.header_row) == (3, 2, 0)
    assert reader.parse_all()[info.name].to_dict("list") == expected
    assert reader.read_raw_sheet(info.name).shape == (2, 2)


@pytest.mark.parametrize(
    "invalid",
    [
        b"words, only",
        b"one,two\nthree",
        b"\x00A,B\n1,2",
        b"<table>one,two\nthree,four",
        b"PK\x03\x04broken",
    ],
)
def test_damaged_or_unstructured_input_is_not_promoted_to_csv(tmp_path, invalid):
    path = tmp_path / "invalid.xls"
    path.write_bytes(invalid)
    with pytest.raises(FormatError):
        MessyWorkbook(path)


@settings(max_examples=18, deadline=None)
@given(
    rows=st.lists(
        st.lists(
            st.sampled_from(["ordinary", "zero", "missing", "cached"]), min_size=1, max_size=6
        ),
        min_size=1,
        max_size=14,
    )
)
def test_formula_cache_counts_use_physical_rows_and_only_requested_sheets(rows):
    sheet_rows = []
    for index, states in enumerate(rows, 1):
        cells = {
            "ordinary": "<c><v>123</v></c>",
            "missing": "<c><f>1+2</f><v/></c>",
            "zero": "<c><f>1-1</f><v>0</v></c>",
            "cached": "<c><f>1+2</f><v>3</v></c>",
        }
        sheet_rows.append(f'<row r="{index * 3}">' + "".join(cells[x] for x in states) + "</row>")
    out = BytesIO()
    with ZipFile(out, "w") as archive:
        archive.writestr(
            "xl/workbook.xml",
            '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Skip" r:id="rId1"/><sheet name="Read" r:id="rId2"/></sheets></workbook>',
        )
        archive.writestr(
            "xl/_rels/workbook.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Type="worksheet" Id="rId1" Target="worksheets/unread.xml"/><Relationship Type="worksheet" Id="rId2" Target="/xl/tables/renamed.xml"/></Relationships>',
        )
        archive.writestr(
            "xl/tables/renamed.xml",
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
            + "".join(sheet_rows)
            + "</sheetData></worksheet>",
        )
    out.seek(7)
    assert formula_cache_counts(out, ["Read"]) == {
        "Read": (
            sum(bool({"zero", "cached"}.intersection(row)) for row in rows),
            sum("missing" in row for row in rows),
        )
    }
    assert not out.closed and out.tell() == 7


@pytest.mark.parametrize("prefix", [1, 7, 25])
def test_header_without_records_is_never_offered_by_default(tmp_path, prefix):
    book = openpyxl.Workbook()
    path = tmp_path / "labels.xlsx"
    sheet = book.active
    sheet.cell(prefix + 1, 1, "Item")
    sheet.cell(prefix + 1, 2, "Quantity")
    book.save(path)
    book.close()
    (info,) = analyze_excel(path)
    assert (info.header_row, info.row_count, info.col_count) == (prefix, prefix + 1, 2)
    assert info.is_empty and info.skip_reason
    assert read_all_sheets(path) == {}


@pytest.mark.parametrize("index", [1, 4, 7])
def test_text_only_records_with_label_like_values_preserve_the_first_record(tmp_path, index):
    path = tmp_path / "text.xlsx"
    book = openpyxl.Workbook()
    book.active.append(["Item label", "Collection date", "Unit label"])
    records = [(f"sample {i}", "next week", f"item {i}") for i in range(8)]
    records[index] = ("ref", "previous day", "type")
    records.append(("end_id", "start_date", "record_name"))
    for row in records:
        book.active.append(row)
    book.save(path)
    book.close()
    for frame in (read_excel(path), read_all_sheets(path)["Sheet"]):
        assert list(frame.itertuples(index=False, name=None)) == records


@pytest.mark.parametrize("number", [0, 7, -23, 9999999])
def test_integral_double_in_mixed_column_matches_the_range_reader(tmp_path, number):
    book = openpyxl.Workbook()
    path = tmp_path / "mixed.xlsx"
    for row in [
        ["Kind", "Value"],
        ["whole", number],
        ["fraction", 1.75],
        ["text", "007.0"],
        ["id", "tag"],
    ]:
        book.active.append(row)
    book.save(path)
    book.close()
    original = f'r="B2" t="n"><v>{number}</v>'.encode()
    _rewrite(path, {"xl/worksheets/sheet1.xml": [(original, original.replace(b"</v>", b".0</v>"))]})
    expected = [str(number), "1.75", "007.0", "tag"]
    for bounds in (None, "A1:B5"):
        frame = read_excel(path, cell_range=bounds, normalize_numbers=False)
        assert frame.iloc[:, 1].tolist() == expected


@pytest.mark.parametrize("offset", [1, 2, 15])
@pytest.mark.parametrize("width", [2, 7])
def test_blank_prefix_does_not_turn_unlabelled_records_into_headers(tmp_path, offset, width):
    path = tmp_path / "unlabelled.xlsx"
    book = openpyxl.Workbook()
    source = [[row * width + col for col in range(width)] for row in range(5)]
    for r, row in enumerate(source, offset + 1):
        for c, value in enumerate(row, 1):
            book.active.cell(r, c, value)
    book.save(path)
    book.close()
    (info,) = analyze_excel(path)
    assert info.header_row == 0
    assert read_all_sheets(path)[info.name].values.tolist() == source
