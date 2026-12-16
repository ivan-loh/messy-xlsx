"""Benchmark tests using pytest-benchmark for performance regression tracking.

Run with:
    pytest tests/test_performance/test_benchmarks.py -v --benchmark-only
"""

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig
from messy_xlsx.cache import get_structure_cache

# ============================================================================
# Fixtures
# ============================================================================


@pytest.fixture
def xlsx_1000_rows(temp_dir):
    """Create a 1000-row XLSX file for benchmarking."""
    file_path = temp_dir / "bench_1000.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Orders"
    wb.create_sheet("配送")
    ws.append(["id", "name", "amount", "date", "status"])
    for i in range(1000):
        ws.append(
            [i, f"Item {i}", i * 3.125, f"2024-01-{1 + i % 28:02d}", "active" if i % 2 else "held"]
        )
    wb.save(file_path)
    wb.close()
    return file_path


@pytest.fixture
def xlsx_with_merged(temp_dir):
    """Create an XLSX file with merged cells for benchmarking."""
    file_path = temp_dir / "bench_merged.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Category", "Item", "Value"])
    for i in range(100):
        ws.append([f"Cat {i // 10}", f"Item {i}", i * 2.5])
    # Merge some category cells
    for start in range(2, 102, 10):
        ws.merge_cells(start_row=start, start_column=1, end_row=start + 9, end_column=1)
    wb.save(file_path)
    wb.close()
    return file_path


@pytest.fixture
def csv_1000_rows(temp_dir):
    """Create a 1000-row CSV file for benchmarking."""
    file_path = temp_dir / "bench_1000.csv"
    lines = ["id,name,amount,date,status"]
    for i in range(1000):
        status = "active" if i % 2 else "held"
        lines.append(f"{i},Item {i},{i * 3.125},2024-01-{1 + i % 28:02d},{status}")
    file_path.write_text("\n".join(lines))
    return file_path


def _measure_cold_read(benchmark, path, target):
    """Evict just the relevant structure outside the timed part of each round."""

    def setup():
        get_structure_cache().invalidate(path)

    return benchmark.pedantic(target, setup=setup, rounds=5)


@pytest.mark.slow
@pytest.mark.parametrize(
    ("source", "normalize", "auto_detect"),
    [
        ("xlsx_1000_rows", True, True),
        ("xlsx_1000_rows", False, True),
        ("xlsx_1000_rows", True, False),
        ("csv_1000_rows", True, True),
    ],
    ids=["xlsx", "xlsx-raw", "xlsx-manual", "csv"],
)
def test_parse_1000_rows(benchmark, request, source, normalize, auto_detect):
    path = request.getfixturevalue(source)
    config = SheetConfig(normalize=normalize, auto_detect=auto_detect)

    def parse():
        with MessyWorkbook(path, sheet_config=config) as wb:
            return wb.to_dataframe()

    frame = _measure_cold_read(benchmark, path, parse)
    dates = [f"2024-01-{1 + i % 28:02d}" for i in range(1000)]
    expected = pd.DataFrame(
        {
            "id": range(1000),
            "name": [f"Item {i}" for i in range(1000)],
            "amount": [i * 3.125 for i in range(1000)],
            "date": pd.to_datetime(dates) if normalize else dates,
            "status": ["held", "active"] * 500,
        }
    )
    pd.testing.assert_frame_equal(frame, expected, check_exact=True)


@pytest.mark.slow
def test_parse_with_merged_cells(benchmark, xlsx_with_merged):
    config = SheetConfig(merge_strategy="fill")

    def parse():
        with MessyWorkbook(xlsx_with_merged, sheet_config=config) as wb:
            return wb.to_dataframe()

    frame = _measure_cold_read(benchmark, xlsx_with_merged, parse)
    assert frame.to_dict("list") == {
        "category": [f"Cat {group}" for group in range(10) for _ in range(10)],
        "item": [f"Item {i}" for i in range(100)],
        "value": [i * 2.5 for i in range(100)],
    }


@pytest.mark.slow
@pytest.mark.parametrize("cached", [False, True], ids=["cold", "cached"])
def test_structure_detection_1000_rows(benchmark, xlsx_1000_rows, cached):
    def detect():
        with MessyWorkbook(xlsx_1000_rows) as wb:
            return wb.get_structure()

    if cached:
        detect()
        structure = benchmark.pedantic(detect, rounds=5)
    else:
        structure = _measure_cold_read(benchmark, xlsx_1000_rows, detect)
    assert (structure.header_row, structure.header_rows_count) == (1, 1)
    assert (structure.data_start_row, structure.data_end_row) == (1, 1001)
    assert (structure.data_start_col, structure.data_end_col) == (1, 5)


@pytest.mark.slow
def test_sheet_names_lookup(benchmark, xlsx_1000_rows):
    def get_names():
        with MessyWorkbook(xlsx_1000_rows) as wb:
            return wb.sheet_names

    assert benchmark.pedantic(get_names, rounds=5) == ["Orders", "配送"]


@pytest.mark.slow
@pytest.mark.parametrize("case", ["numbers", "plain", "padded", "repeated"])
def test_identifier_normalization(benchmark, case):
    """Time normalization independently of workbook decoding and fixture creation."""
    from messy_xlsx.normalization import NumberNormalizer

    n = 50_000
    values = range(n) if case != "repeated" else [1, 2] * (n // 2)
    source = pd.DataFrame({"ID": values})
    if case != "numbers":
        source["ID"] = source["ID"].astype(str)
    if case == "padded":
        source.iloc[-1, 0] = f"{n - 1:08d}"

    expected = source.copy() if case == "padded" else pd.DataFrame({"ID": values})
    result = benchmark.pedantic(NumberNormalizer().normalize, args=(source,), rounds=5)
    pd.testing.assert_frame_equal(result, expected, check_exact=True)
