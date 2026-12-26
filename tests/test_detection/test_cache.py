"""Contract and concurrency tests for LRUCache and StructureCache."""

from __future__ import annotations

import io
import os
import shutil
from concurrent.futures import ThreadPoolExecutor

import pytest

from messy_xlsx.cache import LRUCache, StructureCache
from messy_xlsx.detection import StructureAnalyzer
from messy_xlsx.models import StructureInfo

pytestmark = pytest.mark.contract


def _make_structure_info(**kwargs) -> StructureInfo:
    defaults = {
        "data_start_row": 1,
        "data_end_row": 10,
        "data_start_col": 1,
        "data_end_col": 5,
        "header_row": 1,
        "header_rows_count": 1,
        "header_confidence": 0.9,
    }
    defaults.update(kwargs)
    return StructureInfo(**defaults)


class TestLRUCache:
    """Core LRU eviction, recency, invalidation, and thread-safety invariants."""

    def test_put_get_recency_and_eviction(self):
        cache: LRUCache[int] = LRUCache(maxsize=3)
        assert cache.get("missing") is None
        assert len(cache) == 0

        cache.put("a", 1)
        cache.put("b", 2)
        cache.put("c", 3)
        assert "a" in cache and "z" not in cache
        assert len(cache) == 3

        # Touching 'a' via get() and 'b' via put() makes 'c' the LRU entry
        assert cache.get("a") == 1
        cache.put("b", 20)
        cache.put("d", 4)
        assert cache.get("c") is None
        assert (cache.get("a"), cache.get("b"), cache.get("d")) == (1, 20, 4)

    def test_invalidate_prefix_and_clear(self):
        cache: LRUCache[int] = LRUCache(maxsize=10)
        cache.put("file1:sheet1", 1)
        cache.put("file1:sheet2", 2)
        cache.put("file2:sheet1", 3)

        assert cache.invalidate("missing") is False
        assert cache.invalidate("file2:sheet1") is True
        assert cache.get("file2:sheet1") is None

        assert cache.invalidate_prefix("other:") == 0
        assert cache.invalidate_prefix("file1:") == 2
        assert len(cache) == 0

        cache.put("x", 9)
        cache.clear()
        assert len(cache) == 0 and cache.get("x") is None

    def test_thread_safe_concurrent_reads_writes_and_invalidations(self):
        cache: LRUCache[int] = LRUCache(maxsize=16)

        def worker(tid: int) -> None:
            for i in range(60):
                key = f"k{tid % 4}:{i % 20}"
                cache.put(key, i)
                _ = cache.get(key)
                if i % 15 == 0:
                    cache.invalidate_prefix(f"k{tid % 4}:")

        with ThreadPoolExecutor(max_workers=8) as pool:
            list(pool.map(worker, range(8)))
        assert len(cache) <= 16


class TestStructureCache:
    """Stat-keyed StructureCache invalidation, isolation, symlink, and stream-bypass contracts."""

    def test_put_get_sheet_variant_isolation_and_mtime_invalidation(self, tmp_path):
        cache = StructureCache(maxsize=10)
        file_path = tmp_path / "book.xlsx"
        file_path.write_bytes(b"placeholder-v1")

        assert cache.get(file_path, "Sheet1") is None
        info1 = _make_structure_info(data_end_row=10, header_confidence=0.8)
        info2 = _make_structure_info(data_end_row=20)
        patterned = _make_structure_info(header_confidence=0.95)

        cache.put(file_path, "Sheet1", info1, variant="")
        cache.put(file_path, "Sheet2", info2, variant="")
        cache.put(file_path, "Sheet1", patterned, variant="first field")

        assert cache.get(file_path, "Sheet1", variant="") == info1
        assert cache.get(file_path, "Sheet2", variant="") == info2
        assert cache.get(file_path, "Sheet1", variant="first field") == patterned
        assert len(cache) == 3

        # Touching mtime invalidates without deleting unrelated keys
        stat = file_path.stat()
        os.utime(file_path, ns=(stat.st_atime_ns, stat.st_mtime_ns + 2_000_000_000))
        assert cache.get(file_path, "Sheet1") is None

        # invalidate() removes all historical versions for file_path while keeping siblings intact
        sibling = tmp_path / "book.xlsx.bak"
        sibling.write_bytes(b"sibling")
        cache.put(sibling, "Sheet1", info1)
        removed = cache.invalidate(file_path)
        assert removed == 3
        assert cache.get(sibling, "Sheet1") == info1

        cache.clear()
        assert len(cache) == 0

    def test_nonexistent_file_is_safe_noop(self, tmp_path):
        cache = StructureCache(maxsize=10)
        absent = tmp_path / "absent.xlsx"
        assert cache.get(absent, "Sheet1") is None
        cache.put(absent, "Sheet1", _make_structure_info())
        assert len(cache) == 0

    def test_symlink_and_relative_path_share_cache_entry(self, tmp_path):
        cache = StructureCache(maxsize=10)
        target = tmp_path / "real.xlsx"
        target.write_bytes(b"content")
        link = tmp_path / "alias.xlsx"
        link.symlink_to(target)

        info = _make_structure_info(data_end_row=42)
        cache.put(target, "Data", info)
        assert cache.get(link, "Data") == info
        assert cache.invalidate(link) == 1
        assert cache.get(target, "Data") is None

    def test_cached_results_are_isolated_from_caller_mutation(self, tmp_path):
        cache = StructureCache()
        file_path = tmp_path / "isolated.xlsx"
        file_path.write_bytes(b"v1")

        info = _make_structure_info(table_ranges=[{"end_row": 10}])
        cache.put(file_path, "Data", info)
        info.table_ranges[0]["end_row"] = 3

        result = cache.get(file_path, "Data")
        assert result is not None and result.table_ranges == [{"end_row": 10}]
        result.table_ranges.clear()
        assert cache.get(file_path, "Data").table_ranges == [{"end_row": 10}]

    def test_file_replacement_with_preserved_timestamp_invalidates_cache(self, tmp_path):
        cache = StructureCache()
        file_path = tmp_path / "target.xlsx"
        file_path.write_bytes(b"original-bytes")
        cache.put(file_path, "Data", _make_structure_info())

        replacement = tmp_path / "target.new"
        shutil.copy2(file_path, replacement)
        replacement.replace(file_path)
        assert cache.get(file_path, "Data") is None

    def test_empty_cache_disabled_and_streams_never_pollute_cache(self, sample_xlsx):
        disabled = StructureCache(maxsize=0)
        analyzer = StructureAnalyzer(disabled)
        assert analyzer.cache is disabled
        analyzer.analyze(sample_xlsx, "Data")
        assert len(disabled) == 0

        enabled = StructureCache(maxsize=16)
        stream_analyzer = StructureAnalyzer(enabled)
        stream_analyzer.analyze(io.BytesIO(sample_xlsx.read_bytes()), "Data")
        assert len(enabled) == 0

    def test_concurrent_structure_cache_access(self, tmp_path):
        cache = StructureCache(maxsize=32)
        files = []
        for i in range(4):
            p = tmp_path / f"f{i}.xlsx"
            p.write_bytes(f"data-{i}".encode())
            files.append(p)

        def worker(idx: int) -> None:
            p = files[idx % len(files)]
            info = _make_structure_info(data_end_row=10 + idx, table_ranges=[{"end_row": 10 + idx}])
            cache.put(p, f"S{idx % 3}", info)
            got = cache.get(p, f"S{idx % 3}")
            if got is not None:
                got.table_ranges.clear()

        with ThreadPoolExecutor(max_workers=8) as pool:
            list(pool.map(worker, range(40)))
        assert len(cache) <= 32
