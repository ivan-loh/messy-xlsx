"""Exercise the benchmark CLI without relying on machine-specific memory usage."""

import json
import runpy
import subprocess
import sys
from pathlib import Path

import pytest

SCRIPT = Path(__file__).resolve().parents[1] / "benchmarks" / "parse.py"
GENERATE_SCRIPT = Path(__file__).resolve().parents[1] / "benchmarks" / "generate.py"


def _benchmark(monkeypatch, peaks, *args):
    samples = iter(peaks)

    def worker(_cmd):
        result = {"seconds": 0.5, "peak_mib": next(samples), "digest": "same"}
        return json.dumps(result).encode()

    monkeypatch.setattr(subprocess, "check_output", worker)
    monkeypatch.setattr(sys, "argv", [str(SCRIPT), "generated.xlsx", *args])
    runpy.run_path(str(SCRIPT), run_name="__main__")


@pytest.mark.parametrize("args", [(), ("--max-peak-mib", "128.5")])
def test_peak_limit_is_optional_and_inclusive(monkeypatch, capsys, args):
    _benchmark(monkeypatch, [120, 128.5, 110], *args)
    captured = capsys.readouterr()
    summary = json.loads(captured.out)
    assert summary["peak_mib"] == 120
    assert summary["runs"] == 3
    assert captured.err == ""


def test_peak_limit_checks_each_unrounded_worker_and_keeps_json(monkeypatch, capsys):
    with pytest.raises(SystemExit) as error:
        _benchmark(monkeypatch, [90, 100.03125, 95], "--max-peak-mib", "100")
    assert error.value.code == 1
    captured = capsys.readouterr()
    assert json.loads(captured.out)["peak_mib"] == 95
    assert "100.03125 MiB" in captured.err
    assert "--max-peak-mib 100" in captured.err


@pytest.mark.parametrize("invalid", ["0", "-1", "nan", "inf"])
def test_invalid_peak_limit_fails_before_running_workers(monkeypatch, capsys, invalid):
    with pytest.raises(SystemExit) as error:
        _benchmark(monkeypatch, [], "--max-peak-mib", invalid)
    assert error.value.code == 2
    assert "--max-peak-mib" in capsys.readouterr().err


@pytest.mark.parametrize("invalid", ["0", "-1", "nan", "inf"])
def test_invalid_elapsed_limit_fails_before_running_workers(monkeypatch, capsys, invalid):
    with pytest.raises(SystemExit) as error:
        _benchmark(monkeypatch, [], "--max-seconds", invalid)
    assert error.value.code == 2
    assert "--max-seconds" in capsys.readouterr().err


def test_elapsed_limit_is_inclusive_and_reports_both_failures(monkeypatch, capsys):
    _benchmark(monkeypatch, [98, 100, 104], "--max-seconds", "0.5")
    assert json.loads(capsys.readouterr().out)["highest_peak_mib"] == 104
    with pytest.raises(SystemExit) as error:
        _benchmark(monkeypatch, [98, 100, 104], "--max-seconds", "0.49999", "--max-peak-mib", "103")
    assert error.value.code == 1
    result = capsys.readouterr()
    assert json.loads(result.out)["seconds"] == 0.5
    assert "--max-seconds" in result.err and "--max-peak-mib" in result.err


@pytest.mark.parametrize("args", [("--mode", "range"), ("--cell-range", "B2:D3")])
def test_cell_range_is_used_only_for_range_benchmarks(monkeypatch, args):
    with pytest.raises(SystemExit) as error:
        _benchmark(monkeypatch, [], *args)
    assert error.value.code == 2


def test_benchmark_generator_rejects_existing_path_and_produces_readable_tables(
    tmp_path, monkeypatch
):
    """benchmarks/generate.py CLI guards existing outputs and produces valid multi-table XLSX."""
    existing = tmp_path / "already_exists.xlsx"
    existing.write_bytes(b"placeholder")
    monkeypatch.setattr(sys, "argv", [str(GENERATE_SCRIPT), str(existing)])
    with pytest.raises(SystemExit) as err:
        runpy.run_path(str(GENERATE_SCRIPT), run_name="__main__")
    assert err.value.code == 2

    target = tmp_path / "tables_bench.xlsx"
    monkeypatch.setattr(sys, "argv", [str(GENERATE_SCRIPT), str(target), "--layout", "tables"])
    runpy.run_path(str(GENERATE_SCRIPT), run_name="__main__")
    assert target.is_file() and target.stat().st_size > 0
    from messy_xlsx import analyze_structure

    structure = analyze_structure(target, "Blocks")
    assert structure.num_tables == 8
