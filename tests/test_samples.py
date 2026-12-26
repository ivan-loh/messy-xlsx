"""Check the committed corpus against independent workbook evidence."""

from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import (
    FormatError,
    FormatType,
    MessyWorkbook,
    StructureError,
    analyze_structure,
    read_excel,
)
from messy_xlsx.parsing import ParseOptions, XLSXHandler


@pytest.mark.parametrize(
    "directory",
    [
        "samples",
        "samples_messy",
        "generated_messy/parseable",
        "generated_messy/borderline",
        "generated_messy/malformed",
    ],
)
def test_corpus_is_present(directory):
    root = Path(__file__).parent / directory
    assert any(p.is_file() and not p.name.startswith("~$") for p in root.glob("*.xlsx")), root


def test_workbook_identity_and_order(sample_file):
    # An independent list also catches a backend quietly returning ["Sheet1"].
    with ZipFile(sample_file) as archive:
        root = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        expected = [node.attrib["name"] for node in root.findall("./{*}sheets/{*}sheet")]
    assert expected
    with MessyWorkbook(sample_file) as book:
        assert book.format_type == FormatType.XLSX
        assert book.sheet_names == expected
        assert [book.get_sheet(name).name for name in expected] == expected


def test_structure_describes_every_sheet(sample_file):
    with MessyWorkbook(sample_file) as book:
        for name in book.sheet_names:
            info = book.get_structure(name)
            assert 1 <= info.data_start_row <= info.data_end_row
            assert 1 <= info.data_start_col <= info.data_end_col
            assert 0 <= info.header_confidence <= 1
            if info.header_row is not None:
                assert info.data_start_row <= info.header_row <= info.data_end_row
            assert info.num_tables == len(info.table_ranges)
            previous_end = 0
            for table in info.table_ranges:
                assert previous_end < table["start_row"] <= table["end_row"] <= info.data_end_row
                assert (
                    info.data_start_col
                    <= table["start_col"]
                    <= table["end_col"]
                    <= info.data_end_col
                )
                previous_end = table["end_row"]


def test_every_data_sheet_parses_in_workbook_order(sample_file):
    with MessyWorkbook(sample_file) as book:
        frames, errors = book.to_dataframes(include_errors=True)
        assert not errors, [err.to_dict() for err in errors]
        assert list(frames) == book.sheet_names
        assert any(not frame.empty for frame in frames.values())
        for name, frame in frames.items():
            assert frame.columns.is_unique, name
            assert frame.index.equals(pd.RangeIndex(len(frame)))
            assert not frame.isna().all(axis=1).any(), name
            assert not frame.isna().all(axis=0).any(), name


def test_raw_cells_match_independent_reader(sample_file):
    # Use the saved cells, independently of inferred data types, headers or
    # locale. Reading a short prefix keeps the large-file test cost bounded.
    _assert_raw_cells_match(sample_file, sample_file, limit=12)


def _assert_raw_cells_match(sample_file, reference, limit):
    options = ParseOptions(header_rows=0, max_rows=limit, merge_strategy="skip")
    reader = XLSXHandler()
    source = openpyxl.load_workbook(reference, read_only=True, data_only=True)
    try:
        for ws in source:
            expected = list(ws.iter_rows(max_row=limit, values_only=False))
            frame = reader.parse(sample_file, ws.title, options)
            assert len(frame) <= limit
            for r, row in enumerate(expected):
                for c, cell in enumerate(row):
                    if cell.value is None and (r >= len(frame) or c >= len(frame.columns)):
                        # Padding at the outer edges need not be materialized.
                        continue
                    actual = frame.iat[r, c]
                    position = (ws.title, r + 1, c + 1)
                    if cell.value is None or cell.data_type == "e":
                        assert pd.isna(actual), position
                    elif isinstance(cell.value, float):
                        assert actual == pytest.approx(cell.value, rel=1e-14, abs=0), position
                    elif isinstance(cell.value, bool):
                        assert pd.api.types.is_bool(actual) and actual == cell.value, position
                    else:
                        assert actual == cell.value, position
    finally:
        source.close()


@pytest.mark.generated
def test_malformed_workbook_requires_intact_sheet_data(malformed_file, tmp_path):
    # Classify the defect from the package itself, independently of filenames
    # and the parser under test. A damaged manifest can leave all cells intact.
    manifest = "[Content_Types].xml"
    with ZipFile(malformed_file) as archive:
        names_in_zip = set(archive.namelist())
        try:
            ElementTree.fromstring(archive.read(manifest))
        except ElementTree.ParseError:
            # Replace only the packaging metadata with a fresh manifest for
            # the same number of sheets, then verify every saved cell once.
            workbook = ElementTree.fromstring(archive.read("xl/workbook.xml"))
            sheets = workbook.findall("./{*}sheets/{*}sheet")
            assert sheets
            template = openpyxl.Workbook()
            for _ in sheets[1:]:
                template.create_sheet()
            stream = BytesIO()
            template.save(stream)
            template.close()
            reference = tmp_path / "reference.xlsx"
            with ZipFile(stream) as clean, ZipFile(reference, "w") as repaired:
                for entry in archive.namelist():
                    repaired.writestr(entry, (clean if entry == manifest else archive).read(entry))
            with MessyWorkbook(malformed_file) as recovered:
                names = [s.attrib["name"] for s in sheets]
                assert recovered.sheet_names == names
            original = openpyxl.load_workbook(reference, read_only=True, data_only=True)
            try:
                limit = max(ws.max_row for ws in original)
            finally:
                original.close()
            _assert_raw_cells_match(malformed_file, reference, limit)
            for name in names:
                pd.testing.assert_frame_equal(
                    read_excel(malformed_file, name), read_excel(reference, name), check_exact=True
                )
                assert analyze_structure(malformed_file, name) == analyze_structure(reference, name)
            return

    expected_error = FormatError if "xl/workbook.xml" not in names_in_zip else StructureError
    for api in (read_excel, analyze_structure):
        with pytest.raises(expected_error) as raised:
            api(malformed_file)
        error = raised.value.to_dict()
        assert error["message"]
        assert error["error"] == expected_error.__name__
        assert error["context"].get("sheet") or error["context"].get("file_path")


def test_key_committed_samples_match_golden_contracts():
    """Lock exact sheet names, dimensions, and leading columns on flagship committed samples."""
    root = Path(__file__).parent / "samples"

    with MessyWorkbook(root / "financial_statements.xlsx") as book:
        frames = book.to_dataframes()
    assert [(name, df.shape, list(df.columns[:3])) for name, df in frames.items()] == [
        ("Income Statement", (14, 6), ["line_item", "q1_2024", "q2_2024"]),
        ("Balance Sheet", (19, 3), ["account", "amount", "category"]),
        ("Cash Flow", (16, 3), ["category", "amount", "section"]),
    ]

    with MessyWorkbook(root / "expense_reports.xlsx") as book:
        exp = book.to_dataframe("Reports")
    assert exp.shape == (200, 9)
    assert list(exp.columns[:4]) == [
        "report_id",
        "employee_name",
        "department",
        "submission_date",
    ]

    for filename, expected_end_row in [
        ("customers.xlsx", 50001),
        ("sales_transactions.xlsx", 100001),
    ]:
        info = analyze_structure(root / filename, "Sheet1")
        assert (info.data_end_row, info.data_end_col, info.header_row) == (expected_end_row, 9, 1)
