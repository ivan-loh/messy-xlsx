"""Representative large workloads and deterministic cache and iterator contracts."""

from itertools import islice
from pathlib import Path
from unittest.mock import Mock

import openpyxl
import pandas as pd
import pytest
from python_calamine import load_workbook

from messy_xlsx import MessyWorkbook, SheetConfig
from messy_xlsx.cache import get_structure_cache


@pytest.mark.slow
@pytest.mark.parametrize(("height", "width"), [(10000, 3), (10, 1000)], ids=["tall", "wide"])
def test_large_rectangular_reads(benchmark, tmp_path, height, width):
    """Time complete parses and then check every distinct row and column."""
    path = tmp_path / "table.xlsx"
    headers = [f"Field_{i}" for i in range(width)]
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet()
    ws.append(headers)
    for row in range(height):
        start = row * width
        ws.append(list(range(start, start + width)))
    wb.save(path)
    wb.close()

    def parse():
        with MessyWorkbook(path) as workbook:
            return workbook.to_dataframe()

    def clear_structure():
        get_structure_cache().invalidate(path)

    frame = benchmark.pedantic(parse, setup=clear_structure, rounds=3)
    assert list(frame.columns) == [header.lower() for header in headers]
    assert frame.shape == (height, width)
    assert frame.to_numpy().ravel().tolist() == list(range(height * width))


@pytest.mark.slow
def test_largest_sample_workbooks():
    """Check the full shape and a raw prefix of each of the largest sample tables."""
    samples = Path(__file__).parents[1] / "samples"
    paths = sorted(
        (p for p in samples.glob("*.xlsx") if not p.name.startswith("~$")),
        key=lambda p: (-p.stat().st_size, p.name),
    )
    assert paths, "The workbook corpus is empty"
    config = SheetConfig(
        auto_detect=False,
        header_rows=0,
        normalize=False,
        include_hidden=True,
        merge_strategy="skip",
    )
    for path in paths[:3]:
        with load_workbook(path) as reference:
            sheet = reference.get_sheet_by_index(0)
            assert sheet.end is not None
            height, width = sheet.end[0] + 1, sheet.end[1] + 1
            prefix = list(islice(sheet.iter_rows(), 12))
            expected = pd.DataFrame(
                [[None] * sheet.start[1] + [None if v == "" else v for v in row] for row in prefix],
                dtype=object,
            )
        with MessyWorkbook(path, sheet_config=config) as workbook:
            frame = workbook.to_dataframe()
        assert frame.shape == (height, width), path.name
        expected.columns = [f"col_{i}" for i in range(width)]
        actual = frame.head(len(prefix)).astype(object)
        pd.testing.assert_frame_equal(
            actual.where(actual.notna(), None), expected, check_exact=True
        )


def test_structure_cache_reused_across_workbook_instances(sample_xlsx, monkeypatch):
    """Verify a miss, a hit, and a fresh scan after invalidation without timing them."""
    cache = get_structure_cache()
    cache.invalidate(sample_xlsx)
    hits = []
    original_get = cache.get

    def lookup(*args, **kwargs):
        result = original_get(*args, **kwargs)
        hits.append(result is not None)
        return result

    monkeypatch.setattr(cache, "get", lookup)
    with MessyWorkbook(sample_xlsx) as workbook:
        first = workbook.get_structure()
    first.hidden_rows.append(999)
    with MessyWorkbook(sample_xlsx) as workbook:
        cached = workbook.get_structure()
    assert cached.hidden_rows == []
    assert cache.invalidate(sample_xlsx) == 1
    with MessyWorkbook(sample_xlsx) as workbook:
        refreshed = workbook.get_structure()
    assert cached == refreshed
    assert (cached.header_row, cached.data_end_row, cached.data_end_col) == (1, 4, 3)
    assert hits == [False, True, False]


def test_row_iterator_reads_only_requested_coordinates(tmp_path, monkeypatch):
    """Observe cell access as each row is requested, including early termination."""
    path = tmp_path / "range.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["ID", "Double", "Triple", "Extra"])
    for row in range(1000):
        wb.active.append([row, row * 2, row * 3, -row])
    wb.save(path)
    wb.close()

    with MessyWorkbook(path) as workbook:
        sheet = workbook.get_sheet()
        read = Mock(wraps=sheet.get_cell)
        monkeypatch.setattr(sheet, "get_cell", read)
        rows = sheet.iter_rows(min_row=2, max_row=100, min_col=2, max_col=3)
        read.assert_not_called()
        assert [cell.value for cell in next(rows)] == [0, 0]
        assert read.call_count == 2
        assert [[cell.value for cell in row] for row in rows] == [
            [2 * i, 3 * i] for i in range(1, 99)
        ]
        assert read.call_count == 198
        read.reset_mock()
        assert [cell.value for cell in next(sheet.iter_rows(min_row=401))] == [399, 798, 1197, -399]
        assert read.call_count == 4
