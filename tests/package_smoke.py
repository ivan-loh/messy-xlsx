"""Exercise a built distribution in a fresh environment without test dependencies."""

import sys
import tomllib
from importlib.metadata import version
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

import openpyxl

import messy_xlsx as api


def main():
    root = Path(__file__).resolve().parents[1]
    project = root / "pyproject.toml"
    with project.open("rb") as f:
        expected_version = tomllib.load(f)["project"]["version"]
    assert api.__version__ == version("messy-xlsx") == expected_version
    if "--allow-editable" not in sys.argv:
        assert not Path(api.__file__).resolve().is_relative_to(root / "src"), (
            f"Smoke test imported source tree instead of built distribution: {api.__file__}"
        )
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
        numbers = source.create_sheet("Measurements")
        readings = [0, 1.25, -8, 3.5]
        numbers.append([])
        for reading in readings:
            numbers.append([reading])
        source.save(path)
        source.close()

        assert api.formula_cache_counts(path) == {sheet.title: (0, 0), numbers.title: (0, 0)}
        info, numeric = api.analyze_excel(path)
        assert (info.name, info.header_row, info.header_rows) == (sheet.title, 1, 1)
        assert (numeric.name, numeric.header_row, numeric.header_rows) == (numbers.title, 1, 0)

        parser = api.MultiSheetParser(path)
        raw = parser.read_raw_sheet(
            info.name, header_row=info.header_row, header_rows=info.header_rows
        )
        assert list(raw.columns) == ["Part ID", "Quantity"]
        assert list(raw.itertuples(index=False, name=None)) == records
        values = parser.read_raw_sheet(
            numeric.name, header_row=numeric.header_row, header_rows=numeric.header_rows
        )
        assert values.iloc[:, 0].tolist() == readings

        frames = api.read_all_sheets(path)
        assert list(frames) == [sheet.title, numbers.title]
        assert frames[numeric.name].iloc[:, 0].tolist() == readings
        frame = frames[info.name]
        assert list(frame.columns) == ["part_id", "quantity"]
        assert list(frame.itertuples(index=False, name=None)) == records
        assert frame.equals(api.read_excel(str(path)))
        numeric_ids = api.read_all_sheets(path, type_hints={"part_id": "INTEGER"})[info.name]
        assert list(numeric_ids.itertuples(index=False, name=None)) == [
            (int(code), quantity) for code, quantity in records
        ]
        preserved = api.read_all_sheets(path, normalize_numbers=False)[info.name]
        assert list(preserved.itertuples(index=False, name=None)) == records
        with parser.open_views() as views:
            first, second = views
        assert isinstance(first, api.SheetViews)
        assert first.info == info and first.raw.equals(raw)
        assert first.normalized.equals(frame) and first.numbers_off.equals(preserved)
        assert second.raw.equals(values)
        assert api.read_excel_tables(str(path))[0].equals(frame)
        preview = api.read_excel(str(path), cell_range="A2:B4", auto_detect=False)
        assert preview.equals(frame.head(2))

        # Stream cursor preservation + CSV round-trip + cached formula mode
        stream = BytesIO(path.read_bytes())
        stream.seek(5)
        assert api.read_excel(stream).equals(frame)
        assert not stream.closed and stream.tell() == 5

        csv_path = Path(directory) / "export.csv"
        csv_path.write_text("Code,Amount\n001,10.5\n002,20.25\n", encoding="utf-8")
        csv_frame = api.read_excel(csv_path)
        assert csv_frame.to_dict("list") == {"code": [1, 2], "amount": [10.5, 20.25]}
        csv_text = api.read_excel(csv_path, type_hints={"code": "STRING"})
        assert csv_text.to_dict("list") == {"code": ["001", "002"], "amount": [10.5, 20.25]}

        with api.MessyWorkbook(
            path, formula_config=api.FormulaConfig(mode=api.FormulaEvaluationMode.CACHED_ONLY)
        ) as wb:
            assert wb.get_cell(sheet.title, 3, 2).value == 0


if __name__ == "__main__":
    main()
