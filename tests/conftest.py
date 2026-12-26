"""
Pytest configuration and fixtures for messy-xlsx tests.
"""

import io
import os
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

import openpyxl
import pytest
from hypothesis import HealthCheck, settings

from messy_xlsx.cache import clear_cache

settings.register_profile("dev", max_examples=50, deadline=None)
settings.register_profile(
    "ci",
    max_examples=40,
    deadline=None,
    derandomize=True,
    database=None,
    print_blob=True,
    suppress_health_check=[HealthCheck.too_slow],
)
settings.register_profile(
    "nightly",
    max_examples=250,
    deadline=None,
    derandomize=False,
    database=None,
    print_blob=True,
    suppress_health_check=[HealthCheck.too_slow],
)
settings.load_profile(os.environ.get("HYPOTHESIS_PROFILE", "ci" if os.environ.get("CI") else "dev"))


@pytest.fixture(autouse=True)
def _isolate_structure_cache():
    """Keep the process-global structure cache isolated between tests."""
    clear_cache()
    try:
        yield
    finally:
        clear_cache()


@pytest.fixture
def temp_dir():
    """Create a temporary directory for test files."""
    with tempfile.TemporaryDirectory() as tmpdir:
        yield Path(tmpdir)


@pytest.fixture
def sample_xlsx(temp_dir):
    """Create a simple XLSX file for testing."""
    file_path = temp_dir / "sample.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"

    # Add headers
    ws.append(["Name", "Age", "City"])

    # Add data
    ws.append(["Alice", 30, "New York"])
    ws.append(["Bob", 25, "Los Angeles"])
    ws.append(["Charlie", 35, "Chicago"])

    wb.save(file_path)
    wb.close()

    return file_path


@pytest.fixture
def messy_xlsx(temp_dir):
    """Create a messy XLSX file with common issues."""
    file_path = temp_dir / "messy.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Report"

    # Title rows (metadata)
    ws.append(["Monthly Sales Report"])
    ws.append(["Generated: 2024-01-15"])
    ws.append([])  # Blank row

    # Headers
    ws.append(["Product", "Q1 Sales", "Q2 Sales", "Total"])

    # Data
    ws.append(["Widget A", 1000, 1200, "=B5+C5"])
    ws.append(["Widget B", 800, 950, "=B6+C6"])
    ws.append([])  # Blank row separator
    ws.append(["Grand Total", "=SUM(B5:B6)", "=SUM(C5:C6)", "=SUM(D5:D6)"])

    wb.save(file_path)
    wb.close()

    return file_path


@pytest.fixture
def european_xlsx(temp_dir):
    """Create XLSX with European number format."""
    file_path = temp_dir / "european.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"

    # Headers
    ws.append(["Item", "Price", "Quantity"])

    # Data with European formatting (stored as text to preserve format)
    ws.append(["Product 1", "1.234,56", "100"])
    ws.append(["Product 2", "2.345,67", "200"])

    wb.save(file_path)
    wb.close()

    return file_path


@pytest.fixture
def multi_table_xlsx(temp_dir):
    """Create XLSX with multiple tables on same sheet."""
    file_path = temp_dir / "multi_table.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"

    # First table
    ws.append(["Table 1: Sales"])
    ws.append(["Product", "Amount"])
    ws.append(["A", 100])
    ws.append(["B", 200])

    # Separator (2+ blank rows)
    ws.append([])
    ws.append([])

    # Second table
    ws.append(["Table 2: Inventory"])
    ws.append(["Product", "Stock"])
    ws.append(["A", 50])
    ws.append(["B", 75])

    wb.save(file_path)
    wb.close()

    return file_path


@pytest.fixture
def merged_cells_xlsx(temp_dir):
    """Create XLSX with merged cells."""
    file_path = temp_dir / "merged.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"

    # Merged header
    ws["A1"] = "Sales Report"
    ws.merge_cells("A1:C1")

    # Sub-headers
    ws.append(["Region", "Q1", "Q2"])

    # Data
    ws.append(["North", 100, 150])
    ws.append(["South", 200, 250])

    wb.save(file_path)
    wb.close()

    return file_path


def _workbooks(directory):
    """Collect every workbook in a corpus in stable order, including new fixtures."""
    root = Path(__file__).parent / directory
    return sorted(p for p in root.glob("*.xlsx") if not p.name.startswith("~$"))


@pytest.fixture(
    scope="module",
    params=[
        *_workbooks("samples"),
        *_workbooks("samples_messy"),
        *(
            pytest.param(path, marks=pytest.mark.generated)
            for group in ("parseable", "borderline")
            for path in _workbooks(f"generated_messy/{group}")
        ),
    ],
    ids=lambda path: f"{path.parent.name}/{path.stem}",
)
def sample_file(request):
    """Valid inputs, including the deliberately messy and borderline workbooks."""
    return request.param


@pytest.fixture(
    scope="module", params=_workbooks("generated_messy/malformed"), ids=lambda p: p.stem
)
def malformed_file(request):
    return request.param


def _set_formula_cache(path, cell_ref, formula, value):
    """Inject an Excel-style cached value into an openpyxl-created workbook."""
    replacement_path = path.with_name(f"{path.stem}-cached{path.suffix}")
    spreadsheet_namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    qualified = f"{{{spreadsheet_namespace}}}"
    previous_prefix = ET._namespace_map.get(spreadsheet_namespace)
    ET.register_namespace("", spreadsheet_namespace)
    replacement_made = False

    try:
        with (
            zipfile.ZipFile(path, "r") as source,
            zipfile.ZipFile(replacement_path, "w") as target,
        ):
            for entry in source.infolist():
                content = source.read(entry.filename)
                if entry.filename == "xl/worksheets/sheet1.xml":
                    root = ET.fromstring(content)
                    cell = root.find(f".//{qualified}c[@r='{cell_ref}']")
                    formula_node = None if cell is None else cell.find(f"{qualified}f")
                    if formula_node is not None and formula_node.text == formula:
                        value_node = cell.find(f"{qualified}v")
                        if value_node is None:
                            value_node = ET.SubElement(cell, f"{qualified}v")
                        value_node.text = str(value)
                        content = ET.tostring(root, encoding="utf-8", xml_declaration=False)
                        replacement_made = True
                target.writestr(entry, content)
    finally:
        if previous_prefix is None:
            ET._namespace_map.pop(spreadsheet_namespace, None)
        else:
            ET._namespace_map[spreadsheet_namespace] = previous_prefix

    assert replacement_made, "formula cache placeholder was not found"
    replacement_path.replace(path)


@pytest.fixture
def set_formula_cache():
    """Write a saved value independently of any optional calculation engine."""
    return _set_formula_cache


def _literal_workbook(rows, *, position=1):
    output = io.BytesIO()
    book = openpyxl.Workbook()
    sheet = book.active
    literals = {}
    for row_number, values in enumerate(rows, 1):
        for column, value in enumerate(values, 1):
            cell = sheet.cell(row_number, column)
            if isinstance(value, str) and value:
                # The writer can translate newlines in its temporary XML file.
                # Give each text cell a placeholder and insert the literal bytes
                # after serialization, independent of the platform's line endings.
                cell.value = cell.coordinate
                text = escape(value, {"\r": "&#13;", "\n": "&#10;"})
                literals[cell.coordinate.encode()] = text.encode("utf-8")
            else:
                cell.value = value
    book.save(output)
    book.close()
    result = io.BytesIO()
    with zipfile.ZipFile(output) as original, zipfile.ZipFile(result, "w") as target:
        for entry in original.infolist():
            content = original.read(entry)
            if entry.filename == "xl/worksheets/sheet1.xml":
                content = re.sub(
                    rb"<t>([A-Z]+[0-9]+)</t>",
                    lambda m: b'<t xml:space="preserve">' + literals.pop(m[1]) + b"</t>",
                    content,
                )
            target.writestr(entry, content)
    assert not literals, "Every literal cell must have been written"
    result.seek(position)
    return result


@pytest.fixture(scope="session")
def literal_workbook():
    """Build a fresh in-memory workbook whose strings are explicitly literal."""
    return _literal_workbook
