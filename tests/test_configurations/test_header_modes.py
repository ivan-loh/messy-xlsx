"""Header selection, confidence boundaries and fallback contracts."""

import math
from io import BytesIO

import openpyxl
import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

from messy_xlsx import MessyWorkbook, SheetConfig, StructureError, read_excel

pytestmark = pytest.mark.contract


def _write(path, rows):
    book = openpyxl.Workbook()
    for row in rows:
        book.active.append(row)
    book.save(path)
    book.close()
    return path


@pytest.mark.parametrize(
    ("mode", "auto_detect", "skip", "expected_header"),
    [
        ("manual", True, 1, 1),
        ("manual", False, 2, 2),
        ("smart", True, 0, 2),
        ("smart", True, 1, 1),
        ("auto", True, 1, 2),
        ("auto", False, 1, 1),
    ],
)
def test_explicit_rows_and_detection_precedence(tmp_path, mode, auto_detect, skip, expected_header):
    rows = [
        ("Inventory",),
        ("First field", "Second field"),
        ("item_code", "unit_cost"),
        ("Part-A", 0),
        ("Part-B", -75),
    ]
    path = _write(tmp_path / "two_candidates.xlsx", rows)
    frame = read_excel(
        path,
        header_detection_mode=mode,
        auto_detect=auto_detect,
        skip_rows=skip,
        normalize=False,
        sanitize_column_names=False,
    )
    assert tuple(frame.columns) == rows[expected_header]
    assert list(frame.itertuples(index=False, name=None)) == rows[expected_header + 1 :]


def test_confidence_boundary_and_case_insensitive_patterns(tmp_path):
    rows = [("Units shipped", "Order region"), (12, "South"), (0, "East")]
    path = _write(tmp_path / "patterns.xlsx", rows)

    def confidence(patterns):
        with MessyWorkbook(path, sheet_config=SheetConfig(header_patterns=patterns)) as workbook:
            return workbook.get_structure().header_confidence

    matching = [r"^UNITS\b", r"REGION$"]
    score = confidence(None)
    assert 0 < score < confidence(matching) <= 1
    assert confidence(["unrelated"]) == score
    assert confidence(None) == score

    def parse(threshold, patterns=None):
        return read_excel(
            path,
            header_detection_mode="auto",
            header_patterns=patterns,
            header_confidence_threshold=threshold,
            header_fallback="error",
            sanitize_column_names=False,
        )

    above = math.nextafter(score, 1)
    with pytest.raises(StructureError, match="confidence"):
        parse(above)
    for frame in (parse(score), parse(above, matching)):
        assert tuple(frame.columns) == rows[0]
        assert list(frame.itertuples(index=False, name=None)) == rows[1:]


@pytest.mark.parametrize("width", [2, 5])
@pytest.mark.parametrize("skip", [0, 1])
@pytest.mark.parametrize("fallback", ["none", "first_row", "error"])
def test_numeric_sheets_use_selected_fallback(tmp_path, width, skip, fallback):
    rows = [tuple(10 * i + j for j in range(width)) for i in range(5)]
    path = _write(tmp_path / "numeric.xlsx", rows)
    config = SheetConfig(
        header_detection_mode="auto",
        header_fallback=fallback,
        skip_rows=skip,
        sanitize_column_names=False,
    )
    with MessyWorkbook(path, sheet_config=config) as workbook:
        assert workbook.get_structure().header_row is None
        if fallback == "error":
            with pytest.raises(StructureError, match="confidence"):
                workbook.to_dataframe()
            return
        frame = workbook.to_dataframe()
    if fallback == "first_row":
        assert list(frame.columns) == [str(value) for value in rows[0]]
        expected = rows[1:]
    else:
        assert list(frame.columns) == [f"col_{i}" for i in range(width)]
        expected = rows[skip:]
    assert list(frame.itertuples(index=False, name=None)) == expected


@settings(max_examples=12, deadline=None, derandomize=True)
@given(
    width=st.integers(2, 9),
    banners=st.integers(0, 5),
    gap=st.booleans(),
    values=st.lists(st.integers(-5000, 5000), min_size=1, max_size=8),
)
def test_generated_headers_and_records_survive_shifting(width, banners, gap, values):
    """Shifting a rectangular table down behind banners and blank rows preserves headers and records."""
    labels = [f"field_{col}" for col in range(width)]
    records = [tuple(value + col for col in range(width)) for value in values]
    stream = BytesIO()
    book = openpyxl.Workbook()
    sheet = book.active
    for n in range(banners):
        sheet.append([f"Inventory {n}"])
    if gap:
        sheet.append([])
    sheet.append(labels)
    for record in records:
        sheet.append(record)
    book.save(stream)
    book.close()

    for config in (
        SheetConfig(),
        SheetConfig(header_detection_mode="auto", header_fallback="error"),
    ):
        with MessyWorkbook(stream, sheet_config=config) as workbook:
            structure = workbook.get_structure()
            frame = workbook.to_dataframe()
        assert structure.header_row == banners + int(gap) + 1
        assert structure.metadata_rows == list(range(1, banners + 1))
        assert structure.suggested_skip_rows == banners + int(gap)
        assert list(frame.columns) == labels
        assert list(frame.itertuples(index=False, name=None)) == records


def test_header_rows_zero_and_two_contract_in_manual_mode(tmp_path):
    """Explicit header_rows=0 and header_rows=2 take effect cleanly in manual mode."""
    rows = [("GroupA", "GroupB"), ("Sub1", "Sub2"), (10, 20), (30, 40)]
    path = _write(tmp_path / "header_rows_contract.xlsx", rows)

    zero_hdr = read_excel(
        path,
        header_detection_mode="manual",
        header_rows=0,
        sanitize_column_names=False,
        normalize=False,
    )
    assert list(zero_hdr.columns) == ["col_0", "col_1"]
    assert len(zero_hdr) == 4

    two_hdr = read_excel(
        path,
        header_detection_mode="manual",
        header_rows=2,
        sanitize_column_names=False,
    )
    assert list(two_hdr.columns) == ["GroupA__Sub1", "GroupB__Sub2"]
    assert two_hdr.values.tolist() == [[10, 20], [30, 40]]
