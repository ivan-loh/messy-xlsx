"""Inferred table boundaries and footer hints must leave usable records."""

from copy import deepcopy
from io import BytesIO
from unittest.mock import patch

import openpyxl
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig, read_excel
from messy_xlsx.parsing.handler_registry import HandlerRegistry

pytestmark = pytest.mark.contract


def _source(rows, *, hidden=()):
    book = openpyxl.Workbook()
    for row in rows:
        book.active.append(row)
    for number in hidden:
        book.active.row_dimensions[number].hidden = True
    stream = BytesIO()
    book.save(stream)
    book.close()
    stream.seek(5)
    return stream


@pytest.mark.parametrize("gap", [2, 5])
@pytest.mark.parametrize("title", [[], ["Inventory"]])
@pytest.mark.parametrize("mode", ["smart", "auto"])
def test_empty_first_fragment_selects_one_populated_table(gap, title, mode):
    records = [["North", 0], ["South", -31]]
    rows = [
        ["Report"],
        *([[]] * gap),
        title,
        ["Region", "Amount"],
        *records,
        [],
        [],
        ["Product", "Stock"],
        ["Pencil", 3],
    ]
    source = _source(rows)
    config = SheetConfig(header_detection_mode=mode)
    before = deepcopy(config)
    with MessyWorkbook(source, sheet_config=config) as workbook:
        structure = deepcopy(workbook.get_structure())
        frame = workbook.to_dataframe()
        assert workbook.get_structure() == structure
        assert config == before
    assert list(frame.columns) == ["region", "amount"]
    assert frame.values.tolist() == records
    assert not source.closed and source.tell() == 5


def test_split_after_labels_retains_original_header_and_first_record():
    source = _source([["City", "Qty"], [], [], ["Oslo", 0], ["Rome", 6]])
    assert read_excel(source).to_dict("list") == {"city": ["Oslo", "Rome"], "qty": [0, 6]}


@pytest.mark.parametrize("include_hidden", [False, True])
def test_table_selection_only_skips_first_if_it_has_no_visible_data(include_hidden):
    rows = [
        ["Code", "Qty"],
        ["A", 1],
        [],
        [],
        ["Region", "Amount"],
        ["East", 2],
        ["West", 7],
    ]
    source = _source(rows, hidden=[2, 4, 6])
    actual = read_excel(source, include_hidden=include_hidden)
    expected = (
        {"code": ["A"], "qty": [1]} if include_hidden else {"region": ["West"], "amount": [7]}
    )
    assert actual.to_dict("list") == expected


def test_missing_markers_are_not_records_after_normalization():
    rows = [["Code", "Qty"], ["NA", "NULL"], [], [], ["Region", "Amount"], ["East", 2]]
    source = _source(rows)
    assert read_excel(source).to_dict("list") == {"region": ["East"], "amount": [2]}
    raw = read_excel(source, normalize=False)
    assert raw.to_dict("list") == {"code": ["NA"], "qty": ["NULL"]}


@pytest.mark.parametrize("label", ["Confidential", "Source: public", "Prepared by delivery team"])
def test_footer_phrases_in_the_only_record_are_kept(label):
    source = _source([["Category", "Count"], [label, 0]])
    assert read_excel(source).to_dict("list") == {"category": [label], "count": [0]}
    assert read_excel(source, skip_footer=1).empty


@pytest.mark.parametrize("hidden", [[], [4], [2, 4]])
def test_footer_excludes_only_visible_footer_rows(hidden):
    rows = [["Region", "Qty"], ["East", 10], ["North", 20], ["Prepared by Staff"]]
    expected = [
        row for number, row in enumerate(rows, 1) if number in (2, 3) and number not in hidden
    ]
    assert read_excel(_source(rows, hidden=hidden)).values.tolist() == expected


def test_manual_offset_and_no_header_are_respected():
    rows = [["Cover"], [], [], ["East", 10], ["North", 20]]
    frame = read_excel(_source(rows), skip_rows=3, header_rows=0, header_detection_mode="manual")
    assert list(frame.columns) == ["col_0", "col_1"]
    assert frame.values.tolist() == rows[3:]


@pytest.mark.parametrize(
    "filters",
    [
        {"drop_regex": "Oslo"},
        {"drop_conditions": [{"column": "city", "value": "Oslo"}]},
        {"cell_range": "A1:B1"},
        {"skip_footer": 5},
    ],
)
def test_explicit_empty_results_do_not_expose_other_sections(filters):
    rows = [["City", "Qty"], ["Oslo", 1], [], [], ["Product", "Stock"], ["Pencil", 3]]
    assert read_excel(_source(rows), **filters).empty


@pytest.mark.parametrize("missing", [True, False])
def test_record_recovery_is_bounded_when_prior_rows_are_only_markers(missing):
    rows = [["Category", "Count"]]
    if missing:
        rows.append(["NA", "NULL"])
    rows.append(["Confidential", 0])
    registry = HandlerRegistry()
    with (
        patch.object(registry, "parse", wraps=registry.parse) as read,
        MessyWorkbook(_source(rows), registry=registry) as book,
    ):
        frame = book.to_dataframe()
    assert frame.to_dict("list") == {"category": ["Confidential"], "count": [0]}
    assert read.call_count <= (2 if missing else 1)


def test_boundary_recovery_keeps_trailing_attribution_out_of_data():
    rows = [["Report"], [], [], ["City", "Qty"], ["Oslo", 4], ["Prepared by Ops"]]
    assert read_excel(_source(rows)).to_dict("list") == {"city": ["Oslo"], "qty": [4]}


@pytest.mark.parametrize("padding", [0, 3, 128])
@pytest.mark.parametrize("hidden", [False, True])
def test_styled_blank_tail_never_moves_the_first_table_boundary(tmp_path, padding, hidden):
    from messy_xlsx import read_all_sheets, read_excel_tables

    path = tmp_path / "sections.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    first = [("alpha", 0), ("beta", 7)]
    second = [(f"part {i}", i, i + 1) for i in range(8)]
    for row in [("Key", "Units"), *first, (), (), ("Part", "Low", "High"), *second]:
        sheet.append(row)
    if padding:
        sheet.cell(sheet.max_row + padding, 1).number_format = "0.00"
    if hidden:
        sheet.row_dimensions[3].hidden = True
    book.save(path)
    book.close()

    direct = read_excel(path)
    assert list(direct.itertuples(index=False, name=None)) == (first[:1] if hidden else first)
    tables = read_excel_tables(path)
    assert len(tables) == 2
    assert list(tables[1].itertuples(index=False, name=None)) == second
    bulk = read_all_sheets(path)["Sheet"]
    assert len(bulk) == len(first) + 1 + len(second)


@pytest.mark.parametrize("formula_mode", [True, False])
@pytest.mark.parametrize("include_hidden", [True, False])
def test_merged_tail_cannot_add_rows_to_earlier_section(formula_mode, include_hidden):
    book = openpyxl.Workbook()
    sheet = book.active
    rows = [
        ["Item", "Units"],
        ["first", 1],
        ["second", 2],
        [],
        [],
        ["Type", "Price"],
        ["other", 12],
        ["extra", 14],
    ]
    for row in rows:
        sheet.append(row)
    sheet.merge_cells("A8:A30")
    sheet.row_dimensions[2].hidden = True
    source = BytesIO()
    book.save(source)
    book.close()
    expected = rows[1:3] if include_hidden else rows[2:3]
    frame = read_excel(source, evaluate_formulas=formula_mode, include_hidden=include_hidden)
    assert frame.values.tolist() == expected
