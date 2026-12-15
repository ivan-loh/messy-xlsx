"""Exercise a built distribution in a fresh environment without test dependencies."""

import tomllib
from importlib.metadata import version
from pathlib import Path
from tempfile import TemporaryDirectory

import openpyxl

import messy_xlsx as api


def main():
    project = Path(__file__).resolve().parents[1] / "pyproject.toml"
    with project.open("rb") as f:
        expected_version = tomllib.load(f)["project"]["version"]
    assert api.__version__ == version("messy-xlsx") == expected_version
    assert Path(api.__file__).with_name("py.typed").is_file()
    with TemporaryDirectory() as directory:
        path = Path(directory) / "generated.xlsx"
        source = openpyxl.Workbook()
        sheet = source.active
        sheet.append(["Inventory summary"])
        sheet.append(["Part ID", "Quantity"])
        records = [("001", 0), ("002", 17), ("003", -2)]
        for record in records:
            sheet.append(record)
        source.save(path)
        source.close()

        assert api.formula_cache_counts(path) == {sheet.title: (0, 0)}
        (info,) = api.analyze_excel(path)
        assert info.header_row == 1
        frame = api.read_all_sheets(path)[info.name]
        assert list(frame.columns) == ["part_id", "quantity"]
        normalized = [(int(code), quantity) for code, quantity in records]
        assert list(frame.itertuples(index=False, name=None)) == normalized
        assert frame.equals(api.read_excel(str(path)))
        preserved = api.read_all_sheets(path, normalize_numbers=False)[info.name]
        assert list(preserved.itertuples(index=False, name=None)) == records


if __name__ == "__main__":
    main()
