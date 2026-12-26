"""Compare selective XML and native table reads with complete XML extraction."""

from datetime import date, datetime, timedelta
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

import openpyxl
import pandas as pd
import pytest
from hypothesis import given, settings
from hypothesis import strategies as st
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import CALENDAR_MAC_1904

from messy_xlsx import FormatError, MessyWorkbook, _window, read_excel, read_excel_tables
from messy_xlsx._source import SourceHandle
from messy_xlsx.parsing import ParseOptions, XLSXHandler, xlsx_handler

pytestmark = pytest.mark.contract
SHEET = "xl/worksheets/sheet1.xml"


def _rewrite(data, edits):
    result = BytesIO()
    with ZipFile(data) as src, ZipFile(result, "w", ZIP_DEFLATED) as dst:
        for name in src.namelist():
            xml = src.read(name)
            if name in edits:
                xml = edits[name](xml)
            dst.writestr(name, xml)
    result.seek(5)
    return result


def _build(rows, *, write_only=False, mac=False):
    book = openpyxl.Workbook(write_only=write_only)
    if mac:
        book.epoch = CALENDAR_MAC_1904
    sheet = book.create_sheet() if write_only else book.active
    for row in rows:
        sheet.append(row)
    data = BytesIO()
    book.save(data)
    book.close()
    data.seek(5)
    return data


def _xml_reference(data, options):
    with SourceHandle(data) as source:
        return XLSXHandler()._parse_openpyxl(source, "Sheet", options)


@pytest.mark.parametrize("top", [1, 501, 1001])
def test_only_projected_cells_construct_python_values(top, monkeypatch):
    rows = ([i, f"ID-{i}", i / 8, i % 2 == 0, None, "unneeded"] for i in range(1000))
    data = _build(rows, write_only=True)
    options = ParseOptions(cell_range=f"B{top}:D{top + 2}", header_rows=0)
    expected = _xml_reference(data, options)
    cells = []
    parse = _window.WorkSheetParser.parse_cell

    def record(self, node):
        cells.append(node.get("r"))
        return parse(self, node)

    monkeypatch.setattr(_window.WorkSheetParser, "parse_cell", record)
    actual = XLSXHandler().parse(data, "Sheet", options)
    pd.testing.assert_frame_equal(actual, expected, check_exact=True)
    assert cells == [f"{col}{row}" for row in range(top, min(top + 3, 1001)) for col in "BCD"]
    assert not data.closed and data.tell() == 5


def test_resolve_only_referenced_shared_strings_and_preserve_rich_text(monkeypatch):
    source = _build([[i % 3, 3, 5] for i in range(10)])
    strings = (
        b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        + b"<si><t>unused</t></si>" * 4
        + b"<si><r><t>rich</t></r><r><t> label</t></r></si><si><t>last</t></si>"
        + b"</sst>"
    )
    buf = _rewrite(
        source,
        {
            "[Content_Types].xml": lambda xml: xml.replace(
                b"</Types>",
                b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>',
            ),
            SHEET: lambda xml: xml.replace(b't="n"', b't="s"').replace(b"<v>3</v>", b"<v>4</v>"),
        },
    )
    with ZipFile(buf, "a") as archive:
        archive.writestr("xl/sharedStrings.xml", strings)
    buf.seek(5)
    seen = []
    from_tree = _window.Text.from_tree

    def count(node):
        result = from_tree(node)
        seen.append(result.content)
        return result

    monkeypatch.setattr(_window.Text, "from_tree", count)
    options = ParseOptions(cell_range="B3:C4", header_rows=0)
    frame = XLSXHandler().parse(buf, "Sheet", options)
    assert frame.values.tolist() == [["rich label", "last"]] * 2
    assert seen == ["rich label", "last"]
    assert buf.tell() == 5 and not buf.closed


@pytest.mark.parametrize("defect", ["truncated", "duplicate"])
def test_out_of_window_xml_errors_are_still_fatal(defect):
    source = _build([[n, n] for n in range(2000)])

    def damage(xml):
        if defect == "truncated":
            return xml[: xml.index(b"</worksheet>")]
        return xml.replace(b'r="B2000"', b'r="B2000" r="A2000"')

    data = _rewrite(source, {SHEET: damage})
    with pytest.raises(FormatError):
        read_excel(data, auto_detect=False, cell_range="A1:B5")
    assert not data.closed and data.tell() == 5


@pytest.mark.parametrize(("top", "left"), [(0, 0), (1, 1), (3, 0)])
def test_many_tables_use_one_ordered_native_traversal(monkeypatch, top, left):
    rows = []
    for block in range(6):
        if rows:
            rows.extend([[], []])
        rows.append([None] * left + ["Item", "Count"])
        rows.extend([[None] * left + [f"block-{block}", n] for n in range(8)])
    data = _build([[]] * top + rows)
    original = XLSXHandler._read_table
    cursors = []

    def record(self, pending, *args):
        result = original(self, pending, *args)
        cursors.append((pending.records, pending.last_row))
        return result

    def unexpected(*args, **kwargs):
        pytest.fail("eligible tables should not reopen the worksheet")

    monkeypatch.setattr(XLSXHandler, "_read_table", record)
    monkeypatch.setattr(XLSXHandler, "_parse_openpyxl", unexpected)
    frames = read_excel_tables(data)
    assert len(frames) == len(cursors) == 6
    assert cursors[0][0] is not None and all(it is cursors[0][0] for it, _ in cursors)
    assert [end for _, end in cursors] == [top + 9 + block * 11 for block in range(6)]
    for block, frame in enumerate(frames):
        assert frame.to_dict("list") == {"item": [f"block-{block}"] * 8, "count": list(range(8))}


@pytest.mark.parametrize("mac", [False, True])
@pytest.mark.parametrize("value", ["_x0020_", " ", datetime(1901, 1, 1), 1.5, timedelta(hours=1)])
def test_text_dates_and_mixed_columns_retain_xml_table_semantics(mac, value):
    data = _build([["Item", "Value"], ["A", value], ["B", "pending"], ["C", 13]], mac=mac)
    with MessyWorkbook(data) as book:
        expected = book.get_sheet().tables[0].to_dataframe()
    (actual,) = read_excel_tables(data)
    pd.testing.assert_frame_equal(actual, expected, check_exact=True)


@pytest.mark.parametrize("serial", [-1.5, -800_000, 3_000_000.25, 4_000_000])
@pytest.mark.parametrize("batched", [False, True])
@pytest.mark.filterwarnings("ignore:Cell .*outside the limits:UserWarning")
def test_date_styles_preserve_xml_semantics_for_extreme_serials(serial, batched, monkeypatch):
    from messy_xlsx.parsing import xlsx_handler

    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["Record", "When", "Quantity"])
    for i in range(24):
        sheet.append([f"entry-{i}", 45_000 if i < 20 else serial, serial])
        sheet.cell(i + 2, 2).number_format = "yyyy-mm-dd"
    data = BytesIO()
    book.save(data)
    book.close()
    data.seek(5)
    if batched:
        monkeypatch.setattr(xlsx_handler, "_BATCH_CELLS", 12)
        monkeypatch.setattr(xlsx_handler, "_MIN_BATCH_ROWS", 2)
    with MessyWorkbook(data) as wb:
        expected = wb.get_sheet().tables[0].to_dataframe()
    (actual,) = read_excel_tables(data)
    pd.testing.assert_frame_equal(actual, expected, check_exact=True)
    assert actual.iloc[-1, 2] == serial
    assert not data.closed and data.tell() == 5


def test_plain_large_numbers_keep_the_native_table_path(monkeypatch):
    data = _build([["Record", "Amount"], ["A", 10**10], ["B", -(10**10)]])

    def unexpected(*args, **kwargs):
        pytest.fail("ordinary numbers should not need the XML reader")

    monkeypatch.setattr(XLSXHandler, "_parse_openpyxl", unexpected)
    (actual,) = read_excel_tables(data)
    assert actual.iloc[:, 1].tolist() == [10**10, -(10**10)]


@pytest.mark.filterwarnings("ignore:Cell .*outside the limits:UserWarning")
def test_date_beyond_native_duration_limits_uses_xml_for_sheet_and_table():
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["Item", "When"])
    for n, serial in enumerate([45_000, -(10**12), 45_001, 45_002]):
        sheet.append([f"entry-{n}", serial])
        sheet.cell(n + 2, 2).number_format = "yyyy-mm-dd"
    data = BytesIO()
    book.save(data)
    book.close()
    data.seek(5)
    expected = read_excel(data, auto_detect=False, cell_range="A1:B5")
    assert pd.isna(expected.iloc[1, 1])
    pd.testing.assert_frame_equal(read_excel(data), expected, check_exact=True)
    (actual,) = read_excel_tables(data)
    pd.testing.assert_frame_equal(actual, expected, check_exact=True)
    assert not data.closed and data.tell() == 5


@settings(max_examples=24, deadline=None)
@given(
    left=st.integers(1, 5),
    top=st.integers(1, 12),
    width=st.integers(1, 6),
    height=st.integers(1, 10),
    header=st.integers(0, 2),
    footer=st.integers(0, 1),
    mac=st.booleans(),
)
def test_windows_match_complete_reader(left, top, width, height, header, footer, mac):
    rows = [
        [i, f"ID-{i}", datetime(2025, 1, i), None, i % 2 == 0, "#N/A", "NA", f"=A{i}*2"]
        for i in range(1, 15)
    ]
    data = _build(rows, mac=mac)
    bounds = (
        f"{get_column_letter(left)}{top}:{get_column_letter(left + width - 1)}{top + height - 1}"
    )
    options = ParseOptions(
        cell_range=bounds, header_rows=header, skip_footer=footer, na_values=["NA"]
    )
    expected = _xml_reference(data, options)
    actual = XLSXHandler().parse(data, "Sheet", options)
    pd.testing.assert_frame_equal(actual, expected, check_exact=True)


@pytest.mark.parametrize(
    ("kind", "value"), [("b", "true"), ("d", "next year"), ("n", "broken"), ("s", "300")]
)
def test_invalid_scalar_after_a_window_still_raises(kind, value):
    data = _build([["Name", "Value"], ["A", 1], ["B", 23]])

    def damage(xml):
        token = b'r="B3" t="n"><v>23</v>'
        assert token in xml
        return xml.replace(token, f'r="B3" t="{kind}"><v>{value}</v>'.encode())

    source = _rewrite(data, {SHEET: damage})
    with pytest.raises(FormatError):
        read_excel(source, auto_detect=False, cell_range="A1:B2")
    if kind in ("b", "d"):
        with pytest.raises(FormatError):
            read_excel_tables(source)
    assert not source.closed and source.tell() == 5


@pytest.mark.parametrize("left", [0, 2])
def test_tall_table_batches_keep_offsets_and_late_mixed_types(left, monkeypatch):
    from messy_xlsx.parsing import xlsx_handler

    data = _build(
        [[], [None] * left + ["Item", "Qty"]]
        + [[None] * left + [f"item{n}", n] for n in range(52)]
        + [[None] * left + ["end", "pending"]]
    )
    with MessyWorkbook(data) as book:
        expected = book.get_sheet().tables[0].to_dataframe()
    monkeypatch.setattr(xlsx_handler, "_BATCH_CELLS", 16)
    monkeypatch.setattr(xlsx_handler, "_MIN_BATCH_ROWS", 3)
    batched = XLSXHandler._batched_frame
    calls = []

    def record(*args, **kwargs):
        calls.append(1)
        return batched(*args, **kwargs)

    monkeypatch.setattr(XLSXHandler, "_batched_frame", record)
    (actual,) = read_excel_tables(data)
    assert len(calls) == 1
    pd.testing.assert_frame_equal(actual, expected, check_exact=True)


@pytest.mark.parametrize(("coordinate", "broken"), [("A1", "???"), ("B4", "AAAA4"), ("B4", "B4.5")])
def test_invalid_cell_coordinates_outside_a_window_still_fail(coordinate, broken):
    data = _build([["Title"], ["Item", "Count"], ["Alpha", 3], ["Beta", 5]])

    def damage(xml):
        token = f'r="{coordinate}"'.encode()
        assert token in xml
        return xml.replace(token, f'r="{broken}"'.encode())

    source = _rewrite(data, {SHEET: damage})
    with pytest.raises(FormatError):
        read_excel(source, auto_detect=False, cell_range="A2:B3")
    assert not source.closed and source.tell() == 5


@pytest.mark.parametrize("literal", [b"NaN", b"inf", b"-Infinity"])
def test_nonfinite_numeric_cells_cannot_turn_into_missing_or_infinite_table_values(literal):
    data = _build([["Item", "Count"], ["Alpha", 3], ["Beta", 5]])
    source = _rewrite(
        data, {SHEET: lambda xml: xml.replace(b"<v>5</v>", b"<v>" + literal + b"</v>")}
    )
    with pytest.raises(FormatError):
        read_excel_tables(source)
    assert not source.closed and source.tell() == 5


@pytest.mark.parametrize(
    "value",
    [
        datetime(2024, 4, 10, 12, 34, 56, 3500),
        datetime(2024, 4, 10, 12, 34, 58, 999500),
        datetime(1906, 4, 10, 23, 59, 59, 999500),
        timedelta(hours=1, minutes=2, microseconds=500),
        timedelta(days=4, microseconds=-500),
    ],
    ids=["timestamp", "next-second", "next-day", "duration", "duration-next-day"],
)
@pytest.mark.parametrize("batched", [False, True])
def test_half_milliseconds_and_rollovers_match_saved_serials(value, batched, monkeypatch):
    # Leave multiple ordinary batches before the first ambiguous serial.
    stream = _build(
        [["Record", "Value"], *[[f"entry-{i}", v] for i, v in enumerate([None] * 12 + [value])]]
    )
    reference = openpyxl.load_workbook(BytesIO(stream.getvalue()), data_only=True)
    expected = reference.active["B14"].value
    reference.close()
    if batched:
        monkeypatch.setattr(xlsx_handler, "_BATCH_CELLS", 8)
        monkeypatch.setattr(xlsx_handler, "_MIN_BATCH_ROWS", 2)
    (frame,) = read_excel_tables(stream)
    assert frame.shape == (13, 2)
    assert frame.iloc[:-1, 1].isna().all()
    assert frame.iloc[-1, 1] == expected
    assert not stream.closed and stream.tell() == 5


def test_whole_dates_keep_native_table_conversion(monkeypatch):
    stream = _build(
        [
            ["Record", "Value"],
            ["entry-0", date(2024, 2, 28)],
            ["entry-1", date(2024, 2, 29)],
            ["entry-2", date(2024, 3, 1)],
        ]
    )

    def unexpected(*args, **kwargs):
        pytest.fail("whole Excel dates should not require a second read")

    monkeypatch.setattr(XLSXHandler, "_parse_openpyxl", unexpected)
    (frame,) = read_excel_tables(stream)
    assert frame.iloc[:, 1].tolist() == [
        datetime(2024, 2, 28),
        datetime(2024, 2, 29),
        datetime(2024, 3, 1),
    ]


def test_window_handles_iso_date_cells_and_inline_rich_text_and_escapes():
    """Window projection handles t='d' ISO dates, inline rich text, and _x005F_ escapes."""
    base = _build([["Label", "When"], ["placeholder", 1], ["outside", 2]])

    def inject(xml):
        xml = xml.replace(
            b'<c r="A2" t="inlineStr"><is><t>placeholder</t></is></c>',
            b'<c r="A2" t="inlineStr"><is><r><t>part1</t></r><r><t> part2</t></r></is></c>',
        )
        xml = xml.replace(
            b'<c r="B2" t="n"><v>1</v></c>',
            b'<c r="B2" t="d"><v>2025-03-14T09:30:00</v></c>',
        )
        return xml.replace(
            b'<c r="B3" t="n"><v>2</v></c>',
            b'<c r="B3" t="d"><v>2025-03-15</v></c>',
        )

    source = _rewrite(base, {SHEET: inject})
    options = ParseOptions(cell_range="A1:B2", header_rows=1)
    expected = _xml_reference(source, options)
    actual = XLSXHandler().parse(source, "Sheet", options)
    pd.testing.assert_frame_equal(actual, expected, check_exact=True)
    assert actual.iloc[0, 0] == "part1 part2"
    assert actual.iloc[0, 1] == datetime(2025, 3, 14, 9, 30, 0)

    # _x005F_ escaped literal in sharedStrings matches XML reader
    esc_base = _build([[0], [1]])
    strings = (
        b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b"<si><t>Literal_x005F_x0020_Tag</t></si><si><t>ok</t></si></sst>"
    )
    esc = _rewrite(
        esc_base,
        {
            "[Content_Types].xml": lambda xml: xml.replace(
                b"</Types>",
                b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>',
            ),
            SHEET: lambda xml: xml.replace(b't="n"', b't="s"'),
        },
    )
    with ZipFile(esc, "a") as archive:
        archive.writestr("xl/sharedStrings.xml", strings)
    esc.seek(5)
    opts = ParseOptions(cell_range="A1:A2", header_rows=0)
    pd.testing.assert_frame_equal(
        XLSXHandler().parse(esc, "Sheet", opts), _xml_reference(esc, opts), check_exact=True
    )


@pytest.mark.parametrize("mac", [False, True])
def test_1900_leap_boundary_and_1904_dates_match_xml_reader(mac):
    """Boundary Excel serials (1, 59, 60, 61) and 1904 dates match complete XML semantics."""
    book = openpyxl.Workbook()
    if mac:
        book.epoch = CALENDAR_MAC_1904
    ws = book.active
    ws.append(["Serial", "Date"])
    for idx, serial in enumerate([1, 59, 61, 45350], start=2):
        ws.append([serial, serial])
        ws.cell(idx, 2).number_format = "yyyy-mm-dd"
    buf = BytesIO()
    book.save(buf)
    book.close()
    buf.seek(5)
    opts = ParseOptions(cell_range="A1:B5", header_rows=1)
    expected = _xml_reference(buf, opts)
    actual = XLSXHandler().parse(buf, "Sheet", opts)
    pd.testing.assert_frame_equal(actual, expected, check_exact=True)


def test_sparse_sheet_bounded_window_reads_without_materializing_far_cell():
    """Bounded cell_range read on a sheet with a far cell at XFD1048576 stays fast and exact."""
    book = openpyxl.Workbook()
    ws = book.active
    ws.append(["Item", "Qty"])
    ws.append(["Alpha", 10])
    ws.append(["Beta", 20])
    ws["XFD1048576"] = 99
    buf = BytesIO()
    book.save(buf)
    book.close()
    buf.seek(5)

    df = read_excel(buf, auto_detect=False, cell_range="A1:B3")
    assert df.to_dict("list") == {"item": ["Alpha", "Beta"], "qty": [10, 20]}
    assert not buf.closed and buf.tell() == 5


def test_multi_table_mid_traversal_fallback_preserves_both_tables():
    """When table 2 triggers an exact-integer XML fallback, both stacked tables remain exact."""
    huge = 2**53 + 1
    rows = [
        ["Item", "Count"],
        ["a", 1],
        ["b", 2],
        [],
        [],
        ["Key", "BigInt"],
        ["x", 10],
        ["y", 123456],
    ]
    base = _build(rows)
    source = _rewrite(
        base, {SHEET: lambda xml: xml.replace(b"<v>123456</v>", f"<v>{huge}</v>".encode())}
    )
    t1, t2 = read_excel_tables(source)
    assert t1.to_dict("list") == {"item": ["a", "b"], "count": [1, 2]}
    assert int(t2["big_int"].iloc[0]) == 10
    assert int(t2["big_int"].iloc[1]) == huge
    assert not source.closed and source.tell() == 5


def test_window_projection_fallback_on_unordered_rows_dtd_and_negative_shared_index():
    """Unordered rows, DTD declarations, and negative shared string indices trigger fallback cleanly."""
    base = _build([["A", "B"], [1, 2], [3, 4]])

    # Unordered row numbers fall back to full reader (returns None from read_window)
    unordered = _rewrite(base, {SHEET: lambda xml: xml.replace(b'r="3"', b'r="2"')})
    with SourceHandle(unordered) as src:
        assert _window.read_window(src, "Sheet", (1, 1, 2, 2)) is None

    # DTD declaration in worksheet causes read_window fallback & FormatError on read
    dtd = _rewrite(base, {SHEET: lambda xml: b"<!DOCTYPE worksheet>" + xml})
    with SourceHandle(dtd) as src:
        assert _window.read_window(src, "Sheet", (1, 1, 2, 2)) is None

    # Negative shared string index fails validation
    neg_sst = _rewrite(
        base, {SHEET: lambda xml: xml.replace(b'r="B3" t="n"><v>4</v>', b'r="B3" t="s"><v>-1</v>')}
    )
    with pytest.raises(FormatError):
        read_excel(neg_sst, auto_detect=False, cell_range="A1:B2")
