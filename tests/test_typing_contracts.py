"""PEP 561 downstream strict mypy typing contracts."""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

import pytest

pytestmark = pytest.mark.contract

_DOWNSTREAM_SNIPPET = """\
from io import BytesIO
import os
from pathlib import Path
import tempfile

import pandas as pd

import messy_xlsx
from messy_xlsx import (
    MessyWorkbook,
    MultiSheetParser,
    SheetError,
    analyze_excel,
    analyze_structure,
    formula_cache_counts,
    read_all_sheets,
    read_excel,
    read_excel_tables,
)
from messy_xlsx.sheet import MessyTable


class CustomPath(os.PathLike[str]):
    def __init__(self, value: str) -> None:
        self._value = value

    def __fspath__(self) -> str:
        return self._value


def check_calls(
    path: Path,
    custom: CustomPath,
    buf: BytesIO,
    spooled: tempfile.SpooledTemporaryFile[bytes],
) -> None:
    df1: pd.DataFrame = read_excel(path)
    df2: pd.DataFrame = read_excel(custom)
    df3: pd.DataFrame = read_excel(buf)
    df4: pd.DataFrame = read_excel(spooled)
    tables: list[pd.DataFrame] = read_excel_tables(path)
    tables_buf: list[pd.DataFrame] = read_excel_tables(buf)
    info = analyze_structure(path)
    info_buf = analyze_structure(buf)
    counts: dict[str, tuple[int, int]] = formula_cache_counts(spooled)

    all_p: dict[str, pd.DataFrame] = read_all_sheets(path)
    all_c: dict[str, pd.DataFrame] = read_all_sheets(custom)
    infos = analyze_excel(custom)
    parser = MultiSheetParser(custom)

    with MessyWorkbook(spooled) as wb:
        frames: dict[str, pd.DataFrame] = wb.to_dataframes()
        first_df: pd.DataFrame = frames["Sheet1"]
        pair: tuple[dict[str, pd.DataFrame], list[SheetError]] = wb.to_dataframes(
            include_errors=True
        )
        dfs, errs = pair
        table = MessyTable(wb.get_sheet("Sheet1"), {"start_row": 1, "end_row": 2, "start_col": 1, "end_col": 2})

    _ = (
        messy_xlsx.__version__,
        df1,
        df2,
        df3,
        df4,
        tables,
        tables_buf,
        info,
        info_buf,
        counts,
        all_p,
        all_c,
        infos,
        parser,
        first_df,
        dfs,
        errs,
        table,
    )
"""


def test_pep561_downstream_strict_mypy(tmp_path):
    """Downstream strict mypy accepts Path, os.PathLike[str], BytesIO, SpooledTemporaryFile, and to_dataframes overloads."""
    pytest.importorskip("mypy")
    snippet = tmp_path / "consumer.py"
    snippet.write_text(_DOWNSTREAM_SNIPPET, encoding="utf-8")
    mypy_ini = tmp_path / "mypy.ini"
    mypy_ini.write_text("[mypy]\n", encoding="utf-8")

    repo_root = Path(__file__).resolve().parents[1]
    env = os.environ.copy()
    env["MYPYPATH"] = str(repo_root / "src")
    proc = subprocess.run(
        [
            sys.executable,
            "-m",
            "mypy",
            f"--config-file={mypy_ini}",
            "--strict",
            "--ignore-missing-imports",
            str(snippet),
        ],
        capture_output=True,
        text=True,
        env=env,
        check=False,
    )
    assert proc.returncode == 0, f"Downstream mypy failed:\n{proc.stdout}\n{proc.stderr}"
