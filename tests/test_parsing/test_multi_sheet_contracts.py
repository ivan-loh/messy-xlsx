"""Cross-check public reads against records generated before workbook serialization."""

import openpyxl
import pandas as pd
import pyarrow as pa
import pytest

from messy_xlsx import (
    MessyWorkbook,
    MultiSheetOptions,
    MultiSheetParser,
    analyze_excel,
    read_all_sheets,
    read_excel,
)

pytestmark = pytest.mark.contract


@pytest.mark.parametrize("reverse", [False, True])
@pytest.mark.parametrize("prefix", [0, 1, 4])
def test_selection_and_reads_follow_physical_layout(tmp_path, reverse, prefix):
    path = tmp_path / "reports.xlsx"
    book = openpyxl.Workbook()
    book.remove(book.active)
    data = {
        "North & East": [("A", 0, 1.25), ("B", -2, 3.75)],
        "東京": [("春", 21, -5.5), ("冬", 2, 0.0), ("秋", 0, 2.5)],
        "Other": [("Product", 45, 4.5)],
    }
    labels = ("region", "qty", "amount")
    order = ["North & East", "Summary", "Other", "Blank", "東京"]
    if reverse:
        order.reverse()
    for name in order:
        sheet = book.create_sheet(name)
        if name == "Summary":
            sheet.append(["Row Labels", "Count of region"])
            sheet.append(["A", 1])
            sheet.append(["Grand Total", 1])
        elif name in data:
            for index in range(prefix):
                sheet.append([f"Report {index}"])
            sheet.append(labels)
            for record in data[name]:
                sheet.append(record)
    book.save(path)
    book.close()

    parser = MultiSheetParser(path)
    info = analyze_excel(path)
    assert [sheet.name for sheet in info] == order
    assert info == parser.analyze_sheets()
    all_frames = read_all_sheets(path)
    assert list(all_frames) == [name for name in order if name in data]
    requested = ["東京", "Blank", "North & East", "Summary", "東京"]
    selected = read_all_sheets(path, sheets=requested)
    assert list(selected) == [name for name in order if name in data and name in requested]
    filtered = read_all_sheets(
        path, sheets=requested, sheet_filter=lambda i: i.row_count > prefix + 3
    )
    assert list(filtered) == ["東京"]

    with MessyWorkbook(path) as workbook:
        for sheet in info:
            if sheet.name not in data:
                continue
            name = sheet.name
            expected = data[name]
            assert (sheet.row_count, sheet.col_count) == (prefix + 1 + len(expected), len(labels))
            assert sheet.header_row == prefix
            assert workbook.get_structure(name).header_row == prefix + 1
            frames = [
                all_frames[name],
                parser.parse_sheet(name),
                parser.read_raw_sheet(name, header_row=sheet.header_row),
                workbook.to_dataframe(name),
                read_excel(path, sheet=name),
            ]
            if name in selected:
                frames.append(selected[name])
            if name in filtered:
                frames.append(filtered[name])
            for frame in frames:
                assert tuple(frame.columns) == labels
                assert list(frame.itertuples(index=False, name=None)) == expected


@pytest.mark.parametrize(
    ("label", "amount", "last", "pivot"),
    [
        ("  rOw LaBeLs ", "Amount", "South", True),
        ("Column Labels", "Count", "South", True),
        ("Region", "Sum of Revenue", "Grand Total", True),
        ("Region", "Count of Units", " GRAND TOTAL ", True),
        ("Region", "Average of Cost", "grand total", True),
        ("Row Labels Archive", "Amount", "Grand Total", False),
        ("Region", "Amount", "Grand Total", False),
        ("Region", "Sum of Revenue", "South", False),
        ("Region", "Estimated sum of revenue", "Grand Total", False),
    ],
)
def test_pivot_evidence_and_opt_in(tmp_path, label, amount, last, pivot):
    path = tmp_path / "classification.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append([label, amount])
    sheet.append(["North", 50])
    sheet.append([last, 60])
    book.save(path)
    book.close()

    (info,) = analyze_excel(path)
    assert info.is_pivot is pivot
    assert info.skip_reason == ("Pivot table" if pivot else None)
    assert list(read_all_sheets(path)) == ([] if pivot else [sheet.title])
    included = read_all_sheets(path, skip_pivots=False, normalize_whitespace=False)
    assert list(included[sheet.title].itertuples(index=False, name=None)) == [
        ("North", 50),
        (last, 60),
    ]


@pytest.mark.parametrize("suffix", ["xls", "xlsx"])
def test_header_scan_boundary_uses_zero_based_offsets(tmp_path, suffix):
    path = tmp_path / f"shifted.{suffix}"
    preamble = [("Generated on 2025-10-01",), ("Page 1 of 1",), ()]
    records = [("東京", 12), ("Oslo", 0), ("Paris", -5)]
    rows = [*preamble, ("City", "Qty"), *records]
    if suffix == "xls":
        xlwt = pytest.importorskip("xlwt")
        book = xlwt.Workbook()
        sheet = book.add_sheet("Report")
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                sheet.write(r, c, value)
        book.save(str(path))
    else:
        book = openpyxl.Workbook()
        book.active.title = "Report"
        for row in rows:
            book.active.append(row)
        book.save(path)
        book.close()

    for limit, offset in [(len(preamble), 0), (len(preamble) + 1, len(preamble))]:
        parser = MultiSheetParser(path, MultiSheetOptions(header_scan_rows=limit))
        (info,) = parser.analyze_sheets()
        assert info.header_row == offset
    parsed = parser.parse_sheet("Report")
    assert list(parsed.columns) == ["city", "qty"]
    assert list(parsed.itertuples(index=False, name=None)) == records


def test_skip_empty_false_post_normalization_empty_and_cross_sheet_schema_drift(tmp_path):
    """Exercise skip_empty=False, all-NA post-normalization sheets, schema drift with shared hints, and errors."""
    path = tmp_path / "multi_edge.xlsx"
    wb = openpyxl.Workbook()

    s1 = wb.active
    s1.title = "Orders"
    s1.append(["Order ID", "Price", "Plant"])
    s1.append(["001", "1.234,50", "1&3"])
    s1.append(["002", "2.500,00", 3])

    # Different schema (no Order ID column; should not fail when type_hints mentions order_id)
    s2 = wb.create_sheet("Events")
    s2.append(["Date", "Event", "Value"])
    s2.append(["2025-01-01", "Sale", 1000])
    s2.append(["2025-01-02", "Return", -50])

    # Sheet that looks populated structurally, then empties after missing-value normalization
    s3 = wb.create_sheet("AllMissing")
    s3.append(["ColA", "ColB"])
    s3.append(["N/A", "null"])
    s3.append(["NA", ""])

    # Completely blank sheet
    wb.create_sheet("Blank")

    # Sheet with metadata row containing text + Excel date serial in col 15
    s5 = wb.create_sheet("MetaSerial")
    s5.append(["Printed Date : 15-01-2025"] + [None] * 13 + [45672])
    s5.append(["Order_No", "Type", "Date", "Customer", "Status"])
    s5.append(["ORD001", "A", "2025-01-10", "ACME", "OPEN"])
    s5.append(["ORD002", "B", "2025-01-11", "CORP", "CLOSED"])

    wb.save(path)
    wb.close()

    # skip_empty=False surfaces Blank without skip_reason="Empty sheet"
    infos_keep_empty = MultiSheetParser(path, MultiSheetOptions(skip_empty=False)).analyze_sheets()
    blank_info = next(i for i in infos_keep_empty if i.name == "Blank")
    assert blank_info.is_empty is True
    assert blank_info.skip_reason is None

    # Shared type_hints & separators work cleanly across divergent schemas; Arrow validation passes
    results = read_all_sheets(
        path,
        sheets=["Orders", "Events", "AllMissing", "MetaSerial"],
        type_hints={"order_id": "INTEGER"},
        decimal_separator=",",
        thousands_separator=".",
    )
    assert set(results) == {"Orders", "Events", "MetaSerial"}
    assert results["Orders"]["order_id"].tolist() == [1, 2]
    assert results["Orders"]["price"].tolist() == [1234.5, 2500.0]
    assert results["Orders"]["plant"].tolist() == ["1&3", "3"]
    pa.Table.from_pandas(results["Orders"], preserve_index=False).validate(full=True)

    assert results["Events"]["date"].tolist() == [
        pd.Timestamp(2025, 1, 1),
        pd.Timestamp(2025, 1, 2),
    ]
    assert results["MetaSerial"].to_dict("list") == {
        "order_no": ["ORD001", "ORD002"],
        "type": ["A", "B"],
        "date": [pd.Timestamp(2025, 1, 10), pd.Timestamp(2025, 1, 11)],
        "customer": ["ACME", "CORP"],
        "status": ["OPEN", "CLOSED"],
    }

    # Default padded ID preservation (without INTEGER hint)
    padded = read_all_sheets(path, sheets=["Orders"])["Orders"]
    assert padded["order_id"].tolist() == ["001", "002"]

    # open_views on AllMissing yields normalized=None cleanly
    with MultiSheetParser(path, MultiSheetOptions(sheets=["AllMissing"])).open_views() as views:
        (all_missing_view,) = list(views)
    assert all_missing_view.normalized is None

    # Requesting a nonexistent sheet in sheets=[] filter returns {} cleanly
    assert read_all_sheets(path, sheets=["DoesNotExist"]) == {}
