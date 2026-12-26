"""Table-local header decisions should survive selection and visibility changes."""

from copy import deepcopy
from io import BytesIO

import openpyxl
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig, StructureError, read_excel_tables

pytestmark = pytest.mark.contract


def _source(rows, *, hidden=()):
    book = openpyxl.Workbook()
    for row in rows:
        book.active.append(row)
    for number in hidden:
        book.active.row_dimensions[number].hidden = True
    source = BytesIO()
    book.save(source)
    book.close()
    return source


@pytest.mark.parametrize("pattern_on_workbook", [True, False])
@pytest.mark.parametrize("second_table", [True, False])
def test_table_patterns_can_override_defaults_without_mutating_them(
    pattern_on_workbook, second_table
):
    prefix = [["Code", "Price"], ["Widget", 9], [], []] if second_table else []
    rows = [
        ["Label group", "Segment group"],
        ["Order region", "Units shipped"],
        ["North", 42],
    ]
    plain = SheetConfig(normalize=False)
    matched = SheetConfig(normalize=False, header_patterns=[r"units\s+shipped"])
    defaults, override = (matched, plain) if pattern_on_workbook else (plain, matched)
    expected = {
        True: {"order_region": ["North"], "units_shipped": [42]},
        False: {"label_group": ["Order region", "North"], "segment_group": ["Units shipped", 42]},
    }

    with MessyWorkbook(_source([*prefix, *rows]), sheet_config=defaults) as book:
        sheet = book.get_sheet()
        table = sheet.tables[-1]
        before = deepcopy((defaults, override, sheet.structure))
        assert table.to_dataframe().to_dict("list") == expected[pattern_on_workbook]
        assert table.to_dataframe(override).to_dict("list") == expected[not pattern_on_workbook]
        assert table.to_dataframe().to_dict("list") == expected[pattern_on_workbook]
        assert (defaults, override, sheet.structure) == before


@pytest.mark.parametrize("mode", ["manual", "smart", "auto"])
@pytest.mark.parametrize("banners", [2, 4])
@pytest.mark.parametrize("include_hidden", [False, True])
def test_table_offsets_are_local_to_visible_rows(mode, banners, include_hidden):
    prefix = [["Code", "Cost"], ["Other", 9], [], []]
    preamble = [[f"Banner {index}"] for index in range(banners)]
    records = [["East", 1], ["West", 2], ["North", 3]]
    rows = [*prefix, *preamble, ["Region", "Qty"], *records]
    header = len(prefix) + len(preamble) + 1
    hidden_banners = list(range(len(prefix) + 1, header, 2))
    hidden = [1, *hidden_banners, header + 2]
    visible_skip = banners if include_hidden else banners - len(hidden_banners)
    config = SheetConfig(
        header_detection_mode=mode,
        skip_rows=1 if mode == "auto" else visible_skip,
        include_hidden=include_hidden,
    )
    with MessyWorkbook(_source(rows, hidden=hidden)) as book:
        table = book.get_sheet().tables[1]
        frame = table.to_dataframe(config)
    assert list(frame.columns) == ["region", "qty"]
    assert frame.values.tolist() == (records if include_hidden else records[::2])


@pytest.mark.parametrize("auto_detect", [True, False])
def test_skip_counts_only_visible_rows_even_when_no_header_is_requested(auto_detect):
    rows = [[value, 10 * value] for value in range(1, 6)]
    config = SheetConfig(
        auto_detect=auto_detect,
        header_detection_mode="auto",
        header_fallback="none",
        skip_rows=2,
        header_rows=0,
    )
    with MessyWorkbook(_source(rows, hidden=[2, 3])) as book:
        table = book.get_sheet().tables[0]
        assert table.to_dataframe(config).values.tolist() == rows[-1:]
        config.skip_rows = 3
        with pytest.raises(StructureError, match="No rows remain"):
            table.to_dataframe(config)


@pytest.mark.parametrize("wide_first", [False, True])
@pytest.mark.parametrize("width, offset", [(7, 0), (12, 3)])
def test_unrelated_wide_table_does_not_change_neighbor_header(wide_first, width, offset):
    narrow = [[None] * offset + row for row in [["Inventory"], ["Product", "Qty"], ["North", 42]]]
    wide = [[f"field_{i}" for i in range(width)], list(range(width))]
    first, second = (wide, narrow) if wide_first else (narrow, wide)
    source = _source([*first, [], [], *second])
    frames = read_excel_tables(source)
    assert len(frames) == 2
    narrow_frame, wide_frame = frames[::-1] if wide_first else frames
    assert narrow_frame.to_dict("list") == {"product": ["North"], "qty": [42]}
    assert list(wide_frame.columns) == wide[0]
    assert wide_frame.values.tolist() == wide[1:]


def test_table_selection_retains_detected_number_formats_and_explicit_footer():
    rows = [
        ["Selling price"],
        ["Product", "Amount"],
        ["One", "1.234,50"],
        ["Two", "2.345,99"],
        ["Total", "3.580,49"],
    ]
    with MessyWorkbook(_source(rows)) as book:
        table = book.get_sheet().tables[0]
        frame = table.to_dataframe(SheetConfig(skip_footer=1))
    assert frame.to_dict("list") == {"product": ["One", "Two"], "amount": [1234.5, 2345.99]}


def test_multi_table_per_table_divergent_locale_and_merges_in_second_table(tmp_path):
    """Table 1 (US amounts) and Table 2 (EU amounts + merged region cells) parse independently."""
    path = tmp_path / "divergent_tables.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Product", "USD_Amount"])
    ws.append(["Alpha", "$1,234.50"])
    ws.append(["Beta", "$2,500.75"])
    ws.append([])
    ws.append([])
    ws.append(["Region", "Units", "EUR_Amount"])
    ws.append(["Berlin", 10, "1.234,50"])
    ws.append([None, 20, "2.500,75"])
    ws.merge_cells("A7:A8")
    wb.save(path)
    wb.close()

    t1, t2 = read_excel_tables(path)
    assert t1.to_dict("list") == {"product": ["Alpha", "Beta"], "usd_amount": [1234.5, 2500.75]}
    assert t2.to_dict("list") == {
        "region": ["Berlin", "Berlin"],
        "units": [10, 20],
        "eur_amount": [1234.5, 2500.75],
    }
