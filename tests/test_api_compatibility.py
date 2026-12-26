"""Calls supported by 0.11.0 must still bind to the same parameters."""

import inspect
from dataclasses import MISSING, fields, is_dataclass
from enum import Enum
from io import BytesIO

import openpyxl
import pytest

import messy_xlsx as api
from messy_xlsx import sheet

pytestmark = pytest.mark.contract


def _call(*required, keyword_only=(), extra_keywords=False, **defaults):
    """Keep the released argument order and the defaults visible to callers."""
    return required, defaults, keyword_only, extra_keywords


FUNCTIONS = {
    "analyze_excel": _call("file_path"),
    "analyze_structure": _call("file_path", sheet=None),
    "formula_cache_counts": _call("file_path", sheets=None),
    "read_all_sheets": _call("file_path", extra_keywords=True),
    "read_excel": _call("file_path", sheet=None, extra_keywords=True),
    "read_excel_tables": _call("file_path", sheet=None),
    "sanitize_column_name": _call("name", max_length=300),
}

CONSTRUCTORS = {
    "CellValue": _call(
        "value",
        formula=None,
        is_merged=False,
        is_hidden=False,
        data_type=api.DataType.EMPTY,
        original_format=None,
    ),
    "FormatInfo": _call(
        "format_type",
        confidence=1.0,
        version=None,
        encoding=None,
        has_macros=False,
        is_encrypted=False,
        is_compressed=False,
    ),
    "FormulaConfig": _call(
        mode=api.FormulaEvaluationMode.CACHED_WITH_FALLBACK,
        circular_strategy=api.CircularRefStrategy.ERROR,
        max_iterations=100,
        max_depth=1000,
        unsupported_value="#UNSUPPORTED",
        raise_on_unsupported=False,
    ),
    "MessyWorkbook": _call(
        "file_path_or_buffer", sheet_config=None, formula_config=None, filename=None, registry=None
    ),
    "MultiSheetOptions": _call(
        sheets=None,
        skip_pivots=True,
        skip_empty=True,
        min_rows=2,
        min_cols=1,
        header_scan_rows=10,
        clean_column_names=True,
        ensure_type_consistency=True,
        use_extended_missing_list=False,
        preserve_types=True,
        normalize_numbers=True,
        decimal_separator=None,
        thousands_separator=None,
        sheet_filter=None,
        normalize_dates=True,
        normalize_whitespace=True,
        type_hints={},
        keyword_only=("type_hints",),
    ),
    "MultiSheetParser": _call("file_path", options=None),
    "SheetConfig": _call(
        skip_rows=0,
        header_rows=1,
        skip_footer=0,
        cell_range=None,
        column_renames={},
        type_hints={},
        auto_detect=True,
        include_hidden=False,
        merge_strategy=api.MergeStrategy.FILL,
        locale=None,
        evaluate_formulas=True,
        drop_regex=None,
        drop_conditions=[],
        header_detection_mode=api.HeaderDetectionMode.SMART,
        header_confidence_threshold=0.7,
        header_fallback=api.HeaderFallback.FIRST_ROW,
        multi_row_headers=False,
        header_patterns=None,
        normalize=True,
        normalize_dates=True,
        normalize_numbers=True,
        normalize_whitespace=True,
        use_extended_missing_list=False,
        preserve_types=True,
        ensure_type_consistency=True,
        decimal_separator=None,
        thousands_separator=None,
        sanitize_column_names=True,
    ),
    "SheetError": _call("sheet_name", "error_type", "message", context={}),
    "SheetViews": _call("info", normalized=None, numbers_off=None, raw=None),
    "SheetInfo": _call(
        "name",
        "row_count",
        "col_count",
        "header_row",
        is_empty=False,
        is_pivot=False,
        skip_reason=None,
        header_rows=1,
        keyword_only=("header_rows",),
    ),
    "StructureInfo": _call(
        "data_start_row",
        "data_end_row",
        "data_start_col",
        "data_end_col",
        "header_row",
        "header_rows_count",
        "header_confidence",
        metadata_rows=[],
        metadata_type="unknown",
        merged_ranges=[],
        merged_in_headers=False,
        merged_in_data=False,
        hidden_rows=[],
        hidden_columns=[],
        detected_locale="en_US",
        decimal_separator=".",
        thousands_separator=",",
        num_tables=1,
        table_ranges=[],
        blank_rows=[],
        inconsistent_columns=False,
        has_formulas=False,
        sparse_columns=[],
        suggested_skip_rows=0,
        suggested_skip_footer=0,
        suggested_overrides={},
        is_empty=False,
        is_pivot=False,
    ),
    "MessyXlsxError": _call("message", context=None),
    "CircularReferenceError": _call("message", cycle=None, extra_keywords=True),
    "FileError": _call("message", file_path=None, operation=None, extra_keywords=True),
    "FormatError": _call(
        "message", file_path=None, detected_format=None, attempted_formats=None, extra_keywords=True
    ),
    "FormulaError": _call("message", cell_ref=None, formula=None, extra_keywords=True),
    "NormalizationError": _call(
        "message", column=None, row=None, value=None, expected_type=None, extra_keywords=True
    ),
    "StructureError": _call("message", sheet=None, detection_phase=None, extra_keywords=True),
    "UnsupportedFunctionError": _call("function_name", cell_ref=None, extra_keywords=True),
}

METHODS = {
    "MessyWorkbook.get_sheet": _call(name=None),
    "MessyWorkbook.to_dataframe": _call(sheet=None, config=None),
    "MessyWorkbook.to_dataframes": _call(config=None, include_errors=False),
    "MessyWorkbook.get_structure": _call(sheet=None),
    "MessyWorkbook.get_cell": _call("sheet", "row", "col"),
    "MessyWorkbook.get_cell_by_ref": _call("ref"),
    "MessyWorkbook.close": _call(),
    "MessySheet.get_cell": _call("row", "col"),
    "MessySheet.iter_rows": _call(min_row=1, max_row=None, min_col=1, max_col=None),
    "MessySheet.to_dataframe": _call(config=None),
    "MessyTable.to_dataframe": _call(config=None),
    "MultiSheetParser.read_raw_sheet": _call(
        "sheet_name", header_row=0, header_rows=1, keyword_only=("header_row", "header_rows")
    ),
    "MultiSheetParser.analyze_sheets": _call(),
    "MultiSheetParser.open_views": _call(),
    "MultiSheetParser.parse_all": _call(),
    "MultiSheetParser.parse_sheet": _call("sheet_name"),
    "MessyXlsxError.to_dict": _call(),
    "SheetError.to_dict": _call(),
}


def _check_call(target, contract):
    required, defaults, keyword_only, extra_keywords = contract
    signature = inspect.signature(target)
    signature.bind(**dict.fromkeys(required))  # No newly required arguments.
    if extra_keywords:
        assert any(p.kind == p.VAR_KEYWORD for p in signature.parameters.values())

    # Distinct tokens detect silent swaps even when all old calls still bind.
    tokens = {name: object() for name in (*required, *defaults)}
    positional = [key for key in tokens if key not in keyword_only]
    for count in range(len(positional) + 1):
        kwargs = tokens.copy()
        args = [kwargs.pop(name) for name in positional[:count]]
        bound = signature.bind(*args, **kwargs)
        for key, token in tokens.items():
            assert bound.arguments.get(key) is token, key

    # Compare the containers callers get, independent of dataclass factory internals.
    factories = {}
    if is_dataclass(target):
        factories = {
            f.name: f.default_factory for f in fields(target) if f.default_factory is not MISSING
        }
    for name, expected in defaults.items():
        actual = signature.parameters[name].default
        if name in factories:
            actual = factories[name]()
        if isinstance(expected, (list, dict)):
            assert name in factories, name
            assert actual is not factories[name](), name
        assert type(actual) is type(expected), name
        assert actual == expected, name


@pytest.mark.parametrize("name", [*FUNCTIONS, *CONSTRUCTORS])
def test_exported_call(name):
    assert name in api.__all__
    target = getattr(api, name)
    assert inspect.isclass(target) == (name in CONSTRUCTORS)
    _check_call(target, (FUNCTIONS | CONSTRUCTORS)[name])


@pytest.mark.parametrize("name", METHODS)
def test_public_method(name):
    owner, method = name.split(".")
    cls = getattr(sheet if owner in ("MessySheet", "MessyTable") else api, owner)
    # Bind as on an instance without constructing a workbook or opening a path.
    bound = inspect.getattr_static(cls, method).__get__(object(), cls)
    _check_call(bound, METHODS[name])


STRING_ENUMS = {
    "DataType": "empty text number boolean date error formula",
    "FormatType": "xlsx xlsm xlsb xls csv tsv txt unknown",
    "HeaderDetectionMode": "smart auto manual",
    "HeaderFallback": "first_row none error",
    "MergeStrategy": "fill skip first_only",
}
ENUMS = {
    name: {value.upper(): value for value in values.split()}
    for name, values in STRING_ENUMS.items()
}
ENUMS["CircularRefStrategy"] = {"ERROR": "error", "RETURN_CACHED": "cached", "ITERATE": "iterate"}
ENUMS["FormulaEvaluationMode"] = {
    "DISABLED": "disabled",
    "CACHED_ONLY": "cached_only",
    "CACHED_WITH_FALLBACK": "fallback",
    "ALWAYS_EVALUATE": "evaluate",
}


@pytest.mark.parametrize("name", ENUMS)
def test_enum_members_and_values(name):
    assert name in api.__all__
    enum = getattr(api, name)
    assert issubclass(enum, Enum)
    for key, value in ENUMS[name].items():
        assert enum[key].value == value
        assert enum(value) is enum[key]
        if name in STRING_ENUMS:
            assert enum[key] == value


def test_package_all_is_unique_importable_and_completely_locked():
    """Every symbol in messy_xlsx.__all__ is unique, importable, and covered by an API contract."""
    assert len(api.__all__) == len(set(api.__all__))
    for name in api.__all__:
        assert hasattr(api, name), name
    covered = set(FUNCTIONS) | set(CONSTRUCTORS) | set(ENUMS)
    assert set(api.__all__) == covered


def test_public_properties_on_returned_objects():
    source = BytesIO()
    book = openpyxl.Workbook()
    book.active.append(["City", "Amount"])
    book.active.append(["Paris", 4])
    book.active.append(["Lima", 7])
    book.save(source)
    book.close()
    with api.MessyWorkbook(source) as workbook:
        assert workbook.file_path is None and workbook.source is source
        assert workbook.format_type == "xlsx"
        (name,) = workbook.sheet_names
        page = workbook.get_sheet(name)
        assert page.name == name
        assert isinstance(page.structure, api.StructureInfo)
        assert page.has_multiple_tables is False
        (table,) = page.tables
        assert (table.start_row, table.end_row, table.row_count, table.column_count) == (1, 3, 2, 2)
        assert page["B2"].is_formula is False and page["B2"].is_error is False
        assert api.SheetInfo(name, 3, 2, 0).column_count == table.column_count
