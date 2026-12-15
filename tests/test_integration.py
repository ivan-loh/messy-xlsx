"""Basic import and cross-module behavior exercised by callers."""

from importlib import import_module

import pandas as pd
import pytest

import messy_xlsx as api

pytestmark = pytest.mark.contract


@pytest.mark.parametrize(
    "module, name",
    [
        ("models", "CellValue"),
        ("models", "SheetConfig"),
        ("exceptions", "FileError"),
        ("exceptions", "CircularReferenceError"),
        ("formulas", "FormulaConfig"),
        ("multi_sheet", "MultiSheetParser"),
        ("workbook", "MessyWorkbook"),
    ],
)
def test_imports_refer_to_the_same_types(module, name):
    assert getattr(import_module(f"messy_xlsx.{module}"), name) is getattr(api, name)


def test_exception_hierarchy():
    assert issubclass(api.FileError, api.MessyXlsxError)
    assert issubclass(api.CircularReferenceError, api.FormulaError)
    assert issubclass(api.FormulaError, api.MessyXlsxError)


class TestBasicParsing:
    """Test basic file parsing functionality."""

    def test_workbook_sheet_and_helper_agree(self, sample_xlsx):
        expected = pd.DataFrame(
            {
                "name": ["Alice", "Bob", "Charlie"],
                "age": [30, 25, 35],
                "city": ["New York", "Los Angeles", "Chicago"],
            }
        )
        with api.MessyWorkbook(sample_xlsx) as workbook:
            assert workbook.sheet_names == ["Data"]
            sheet = workbook.get_sheet("Data")
            assert sheet.name == "Data"
            pd.testing.assert_frame_equal(workbook.to_dataframe(), expected)
            pd.testing.assert_frame_equal(sheet.to_dataframe(), expected)
        pd.testing.assert_frame_equal(api.read_excel(str(sample_xlsx)), expected)

    def test_table_parse_does_not_mutate_config(self, sample_xlsx):
        """Table-scoped reads must not retain their range on caller config."""
        from messy_xlsx import MessyWorkbook, SheetConfig

        config = SheetConfig()
        with MessyWorkbook(sample_xlsx) as workbook:
            table = workbook.get_sheet("Data").tables[0]
            table.to_dataframe(config)

        assert config.cell_range is None

    def test_cell_access(self, sample_xlsx):
        """Test accessing individual cells."""
        from messy_xlsx import MessyWorkbook

        with MessyWorkbook(sample_xlsx) as workbook:
            # Access by sheet/row/col
            cell = workbook.get_cell("Data", 2, 1)  # First data row, first column
            assert cell.value == "Alice"
            assert cell.data_type == "text"

    def test_cell_by_reference(self, sample_xlsx):
        """Test accessing cells by A1 reference."""
        from messy_xlsx import MessyWorkbook

        with MessyWorkbook(sample_xlsx) as workbook:
            cell = workbook.get_cell_by_ref("Data!A2")
            assert cell.value == "Alice"


class TestStructureDetection:
    """Test structure detection functionality."""

    def test_detect_simple_structure(self, sample_xlsx):
        """Test detecting structure of simple file."""
        from messy_xlsx import MessyWorkbook

        with MessyWorkbook(sample_xlsx) as workbook:
            structure = workbook.get_structure("Data")

            assert structure.header_row == 1
            assert structure.data_end_row == 4
            assert structure.num_tables == 1

    def test_detect_messy_structure(self, messy_xlsx):
        """Test detecting structure of messy file."""
        from messy_xlsx import MessyWorkbook

        with MessyWorkbook(messy_xlsx) as workbook:
            structure = workbook.get_structure()

            assert structure.header_row == 4
            assert {1, 2}.issubset(structure.metadata_rows)

            # messy_xlsx fixture contains formulas
            assert structure.has_formulas is True


class TestFormatDetection:
    """Test file format detection."""

    def test_detect_xlsx_format(self, sample_xlsx):
        """Test detecting XLSX format."""
        from messy_xlsx.detection import FormatDetector

        detector = FormatDetector()
        info = detector.detect(sample_xlsx)

        assert info.format_type == "xlsx"
        assert info.confidence > 0.9


class TestNormalization:
    """Test data normalization."""

    def test_whitespace_normalization(self):
        """Test whitespace cleaning."""
        from messy_xlsx.normalization import WhitespaceNormalizer

        normalizer = WhitespaceNormalizer()
        df = pd.DataFrame(
            {
                "text": ["  hello  ", "world  ", "  foo bar  "],
            }
        )

        result = normalizer.normalize(df)
        assert result["text"].tolist() == ["hello", "world", "foo bar"]

    def test_missing_value_handling(self):
        """Test missing value standardization."""
        from messy_xlsx.normalization import MissingValueHandler

        handler = MissingValueHandler()
        df = pd.DataFrame(
            {
                "col": ["value", "NA", "N/A", "null", ""],
            }
        )

        result = handler.normalize(df, drop_empty_rows=False)
        assert result["col"].isna().tolist() == [False, True, True, True, True]
        assert result["col"].iat[0] == "value"
