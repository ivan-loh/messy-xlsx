"""Pure contract tests for the immutable parse-plan compiler."""

from __future__ import annotations

from copy import deepcopy
from dataclasses import FrozenInstanceError, fields, replace
from typing import Any

import pytest

from messy_xlsx import SheetConfig, StructureInfo
from messy_xlsx.enums import FormatType, HeaderDetectionMode, HeaderFallback, MergeStrategy
from messy_xlsx.exceptions import StructureError
from messy_xlsx.models import TableInfo
from messy_xlsx.parsing import ParseOptions
from messy_xlsx.parsing.parse_plan import (
    ParsePlan,
    _detected_header_rows,
    compile_parse_plan,
    requires_structure_analysis,
    resolve_empty_selection,
    resolve_table_config,
)

pytestmark = pytest.mark.contract


def _structure(**overrides: Any) -> StructureInfo:
    base = StructureInfo(
        data_start_row=1,
        data_end_row=20,
        data_start_col=1,
        data_end_col=4,
        header_row=4,
        header_rows_count=2,
        header_confidence=0.8,
        detected_locale="de_DE",
        suggested_skip_footer=2,
    )
    return replace(base, **overrides)


def _compile_with_structure(config: SheetConfig, structure: StructureInfo) -> ParsePlan:
    return compile_parse_plan(config, structure, "xlsx")


@pytest.mark.parametrize(
    ("config", "structure", "expected_rows"),
    [
        pytest.param(
            SheetConfig(
                header_detection_mode="auto",
                header_confidence_threshold=0.8,
                skip_rows=9,
                header_rows=3,
            ),
            _structure(header_confidence=0.8),
            (3, 2),
            id="auto-accepts-confidence-at-threshold",
        ),
        pytest.param(
            SheetConfig(
                header_detection_mode="auto",
                header_confidence_threshold=0.9,
                header_fallback="first_row",
                skip_rows=9,
                header_rows=3,
            ),
            _structure(header_confidence=0.8),
            (0, 1),
            id="auto-low-confidence-first-row",
        ),
        pytest.param(
            SheetConfig(
                header_detection_mode="auto",
                header_confidence_threshold=0.9,
                header_fallback="none",
                skip_rows=2,
                header_rows=3,
            ),
            _structure(header_confidence=0.8),
            (2, 0),
            id="auto-low-confidence-no-header",
        ),
        pytest.param(
            SheetConfig(header_detection_mode="smart"),
            _structure(),
            (3, 2),
            id="smart-detects-with-default-row-offset",
        ),
        pytest.param(
            SheetConfig(
                header_detection_mode="smart",
                skip_rows=2,
                header_rows=3,
            ),
            _structure(),
            (2, 3),
            id="smart-preserves-explicit-row-offset",
        ),
        pytest.param(
            SheetConfig(
                header_detection_mode="smart",
                header_confidence_threshold=0.9,
                skip_rows=0,
                header_rows=3,
            ),
            _structure(header_confidence=0.8),
            (0, 3),
            id="smart-low-confidence-preserves-config",
        ),
        pytest.param(
            SheetConfig(header_detection_mode="smart"),
            _structure(
                data_start_row=3,
                data_start_col=2,
                data_end_col=2,
                header_row=None,
                header_rows_count=0,
                header_confidence=0.0,
            ),
            (2, 0),
            id="smart-unlabelled-single-column-list",
        ),
        pytest.param(
            SheetConfig(header_detection_mode="smart", include_hidden=False),
            _structure(
                data_start_row=2,
                header_row=2,
                header_rows_count=1,
                header_confidence=0.2,
                hidden_rows=[2],
            ),
            (1, 0),
            id="smart-hidden-first-label-preserves-records",
        ),
        pytest.param(
            SheetConfig(
                header_detection_mode="manual",
                skip_rows=2,
                header_rows=3,
            ),
            _structure(header_confidence=1.0, header_row=10),
            (2, 3),
            id="manual-always-preserves-config",
        ),
    ],
)
def test_header_decision_matrix(
    config: SheetConfig,
    structure: StructureInfo,
    expected_rows: tuple[int, int],
) -> None:
    effective = _compile_with_structure(config, structure)

    assert (effective.skip_rows, effective.header_rows) == expected_rows


def test_auto_error_fallback_preserves_inputs() -> None:
    config = SheetConfig(
        header_detection_mode="auto",
        header_confidence_threshold=0.9,
        header_fallback="error",
        column_renames={"old": "new"},
    )
    structure = _structure(header_confidence=0.4, header_row=None)
    config_before = deepcopy(config)
    structure_before = deepcopy(structure)

    with pytest.raises(StructureError, match="No header detected with sufficient confidence"):
        _compile_with_structure(config, structure)

    assert config == config_before
    assert structure == structure_before


def test_detected_header_rows_requires_header_row() -> None:
    with pytest.raises(ValueError, match="detected header row is required"):
        _detected_header_rows(SheetConfig(), _structure(header_row=None))


@pytest.mark.parametrize("mode", ["auto", "smart"])
@pytest.mark.parametrize(
    ("include_hidden", "expected_skip_rows"),
    [(False, 2), (True, 5)],
)
def test_detected_header_offset_accounts_for_removed_hidden_rows(
    mode: str,
    include_hidden: bool,
    expected_skip_rows: int,
) -> None:
    config = SheetConfig(
        header_detection_mode=mode,
        include_hidden=include_hidden,
    )
    structure = _structure(
        header_row=6,
        header_rows_count=1,
        hidden_rows=[1, 3, 5, 8],
    )

    effective = _compile_with_structure(config, structure)

    assert effective.skip_rows == expected_skip_rows


@pytest.mark.parametrize(
    ("config", "structure", "expected_footer"),
    [
        pytest.param(
            SheetConfig(skip_footer=4),
            _structure(
                num_tables=2,
                table_ranges=[{"start_row": 1, "end_row": 8}],
                suggested_skip_footer=2,
            ),
            4,
            id="user-footer-wins",
        ),
        pytest.param(
            SheetConfig(include_hidden=False),
            _structure(
                data_end_row=20,
                num_tables=2,
                table_ranges=[{"start_row": 1, "end_row": 8}],
                hidden_rows=[10, 12, 19],
                suggested_skip_footer=2,
            ),
            9,
            id="first-table-boundary-adjusts-for-hidden-rows",
        ),
        pytest.param(
            SheetConfig(include_hidden=True),
            _structure(
                data_end_row=20,
                num_tables=2,
                table_ranges=[{"start_row": 1, "end_row": 8}],
                hidden_rows=[10, 12, 19],
                suggested_skip_footer=2,
            ),
            12,
            id="first-table-boundary-includes-hidden-rows",
        ),
        pytest.param(
            SheetConfig(),
            _structure(num_tables=1, suggested_skip_footer=3),
            3,
            id="single-table-uses-detected-footer",
        ),
    ],
)
def test_footer_decision_matrix(
    config: SheetConfig,
    structure: StructureInfo,
    expected_footer: int,
) -> None:
    effective = _compile_with_structure(config, structure)

    assert effective.skip_footer == expected_footer


def test_hidden_rows_beyond_data_region_do_not_reduce_multi_table_footer() -> None:
    config = SheetConfig(include_hidden=False)
    structure = _structure(
        data_end_row=20,
        num_tables=2,
        table_ranges=[{"start_row": 1, "end_row": 8}],
        hidden_rows=[10, 12, 99, 101],
        suggested_skip_footer=2,
    )

    effective = _compile_with_structure(config, structure)

    # Only rows 10 and 12 are both after the first table and inside the
    # detected data region: (20 - 8) - 2 = 10.
    assert effective.skip_footer == 10


@pytest.mark.parametrize(
    ("cell_range", "expected_footer"),
    [
        pytest.param(None, 12, id="whole-sheet"),
        pytest.param("", 12, id="empty-range-is-whole-sheet"),
        pytest.param("A1:B8", 0, id="bounded-range-skips-global-footer-evidence"),
    ],
)
def test_bounded_range_suppresses_automatic_sheet_footer_rules(
    cell_range: str | None,
    expected_footer: int,
) -> None:
    config = SheetConfig(cell_range=cell_range)
    structure = _structure(
        data_end_row=20,
        num_tables=2,
        table_ranges=[{"start_row": 1, "end_row": 8}],
        suggested_skip_footer=2,
    )

    plan = _compile_with_structure(config, structure)

    assert plan.skip_footer == expected_footer


def test_bounded_range_preserves_explicit_caller_footer() -> None:
    config = SheetConfig(cell_range="A1:B8", skip_footer=1)
    structure = _structure(suggested_skip_footer=4)

    plan = _compile_with_structure(config, structure)

    assert plan.skip_footer == 1


def test_structure_application_preserves_every_user_option_and_inputs() -> None:
    config = SheetConfig(
        skip_rows=2,
        header_rows=3,
        skip_footer=4,
        cell_range="B2:F20",
        column_renames={"raw": "clean"},
        type_hints={"amount": "currency"},
        auto_detect=True,
        include_hidden=True,
        merge_strategy="first_only",
        locale="fr_FR",
        evaluate_formulas=False,
        drop_regex="^TOTAL$",
        drop_conditions=[{"column": "status", "value": "void"}],
        header_detection_mode="manual",
        header_confidence_threshold=0.85,
        header_fallback="none",
        multi_row_headers=True,
        header_patterns=["name", "amount"],
        normalize=False,
        normalize_dates=False,
        normalize_numbers=False,
        normalize_whitespace=False,
        use_extended_missing_list=True,
        preserve_types=False,
        ensure_type_consistency=False,
        decimal_separator=",",
        thousands_separator=" ",
        sanitize_column_names=False,
    )
    structure = _structure(
        hidden_rows=[1, 10],
        table_ranges=[{"start_row": 2, "end_row": 12}],
        detected_locale="de_DE",
    )
    config_before = deepcopy(config)
    structure_before = deepcopy(structure)

    effective = _compile_with_structure(config, structure)

    assert effective == ParsePlan(
        skip_rows=2,
        header_rows=3,
        skip_footer=4,
        merge_strategy="skip",
        ignore_hidden=False,
        cell_range="B2:F20",
        data_only=False,
        auto_detect_header=False,
        normalize=False,
        decimal_separator=",",
        thousands_separator=" ",
        use_extended_missing_list=True,
        preserve_types=False,
        type_hints=(("amount", "currency"),),
        skip_normalization_steps=("whitespace", "numbers", "dates", "type_coercion"),
        sanitize_column_names=False,
        column_renames=(("raw", "clean"),),
        drop_regex="^TOTAL$",
        drop_conditions=(("status", "void"),),
    )
    assert config == config_before
    assert structure == structure_before


@pytest.mark.parametrize(
    ("locale", "decimal", "thousands", "expected"),
    [
        ("en_US", None, None, (".", ",")),
        ("de_DE", None, None, (",", ".")),
        ("fr_FR", None, None, (",", " ")),
        ("de_CH", None, None, (".", "'")),
        ("de_DE", ".", "_", (".", "_")),
        ("de_DE", "!", None, ("!", None)),
        ("de_DE", None, "_", (None, "_")),
        ("auto", None, None, (None, None)),
    ],
)
def test_locale_separator_matrix(
    locale: str,
    decimal: str | None,
    thousands: str | None,
    expected: tuple[str | None, str | None],
) -> None:
    config = SheetConfig(
        auto_detect=False,
        locale=locale,
        decimal_separator=decimal,
        thousands_separator=thousands,
    )

    plan = compile_parse_plan(config, None, "xlsx")

    assert (plan.decimal_separator, plan.thousands_separator) == expected


@pytest.mark.parametrize(
    ("configured_locale", "detected_locale", "expected_separators"),
    [
        ("fr_FR", "de_DE", (",", " ")),
        (None, "de_DE", (",", ".")),
    ],
)
def test_explicit_locale_overrides_detected_locale(
    configured_locale: str | None,
    detected_locale: str,
    expected_separators: tuple[str, str],
) -> None:
    config = SheetConfig(locale=configured_locale)
    structure = _structure(detected_locale=detected_locale)

    effective = _compile_with_structure(config, structure)

    assert (effective.decimal_separator, effective.thousands_separator) == expected_separators
    assert effective.infer_column_locale is (configured_locale is None)


@pytest.mark.parametrize(
    ("config", "structure", "expected_merge", "expected_ignore_hidden", "expected_dims"),
    [
        (
            SheetConfig(merge_strategy="fill", include_hidden=False),
            _structure(merged_ranges=[], hidden_rows=[], hidden_columns=[]),
            "skip",
            False,
            None,
        ),
        (
            SheetConfig(merge_strategy="first_only", include_hidden=False),
            _structure(merged_ranges=[(1, 1, 1, 2)], hidden_rows=[7], hidden_columns=[3]),
            MergeStrategy.FIRST_ONLY,
            True,
            ((7,), (3,)),
        ),
        (
            SheetConfig(merge_strategy="fill", include_hidden=True),
            _structure(merged_ranges=[(1, 1, 1, 2)], hidden_rows=[7]),
            MergeStrategy.FILL,
            False,
            None,
        ),
    ],
)
def test_merge_and_hidden_dimension_projection(
    config: SheetConfig,
    structure: StructureInfo,
    expected_merge: MergeStrategy | str,
    expected_ignore_hidden: bool,
    expected_dims: tuple[tuple[int, ...], tuple[int, ...]] | None,
) -> None:
    plan = _compile_with_structure(config, structure)
    assert plan.merge_strategy == expected_merge
    assert plan.ignore_hidden is expected_ignore_hidden
    assert plan.hidden_dimensions == expected_dims


@pytest.mark.parametrize(
    ("format_type", "auto_detect", "expected"),
    [
        ("csv", True, True),
        ("tsv", True, True),
        ("txt", True, True),
        ("csv", False, False),
        ("xlsx", False, False),
    ],
)
def test_text_header_detection_hint_is_format_scoped(
    format_type: str,
    auto_detect: bool,
    expected: bool,
) -> None:
    plan = compile_parse_plan(SheetConfig(auto_detect=auto_detect), None, format_type)
    assert plan.auto_detect_header is expected


@pytest.mark.parametrize("evaluate_formulas", [True, False])
def test_evaluate_formulas_maps_to_data_only(evaluate_formulas: bool) -> None:
    plan = compile_parse_plan(
        SheetConfig(auto_detect=False, evaluate_formulas=evaluate_formulas), None, "xlsx"
    )
    assert plan.data_only is evaluate_formulas
    assert plan.to_parse_options().data_only is evaluate_formulas


@pytest.mark.parametrize(
    ("disabled", "expected_skip_steps"),
    [
        (set(), ()),
        ({"whitespace"}, ("whitespace",)),
        ({"numbers"}, ("numbers",)),
        ({"dates"}, ("dates",)),
        ({"type_coercion"}, ("type_coercion",)),
        (
            {"whitespace", "numbers", "dates", "type_coercion"},
            ("whitespace", "numbers", "dates", "type_coercion"),
        ),
    ],
)
def test_normalization_toggle_projection(
    disabled: set[str],
    expected_skip_steps: tuple[str, ...],
) -> None:
    config = SheetConfig(
        auto_detect=False,
        normalize_whitespace="whitespace" not in disabled,
        normalize_numbers="numbers" not in disabled,
        normalize_dates="dates" not in disabled,
        ensure_type_consistency="type_coercion" not in disabled,
        type_hints={"code": "STRING", "amount": "INTEGER"},
        locale="de_DE",
    )
    plan = compile_parse_plan(config, None, "csv")
    assert plan.skip_normalization_steps == expected_skip_steps

    options = plan.to_parse_options()
    assert options.infer_csv_numbers is ("numbers" not in disabled)
    assert options._csv_grouped_dots is ("numbers" not in disabled)
    assert options.csv_text_columns == ("code",)
    assert options._csv_hint_names == ("code", "amount")


def test_compiled_parse_plan_is_frozen_and_slotted() -> None:
    plan = compile_parse_plan(SheetConfig(auto_detect=False), None, "xlsx")

    assert isinstance(plan, ParsePlan)
    assert "__slots__" in ParsePlan.__dict__
    assert not hasattr(plan, "__dict__")
    with pytest.raises(FrozenInstanceError):
        plan.skip_rows = 99


def test_parse_plan_returns_fresh_parse_options_on_every_call() -> None:
    plan = compile_parse_plan(
        SheetConfig(
            auto_detect=False,
            skip_rows=2,
            header_rows=3,
            skip_footer=4,
            cell_range="B2:D20",
        ),
        None,
        "xlsx",
    )

    first = plan.to_parse_options()
    second = plan.to_parse_options()

    assert isinstance(first, ParseOptions)
    assert first == second
    assert first is not second
    first.skip_rows = 99
    assert plan.to_parse_options().skip_rows == 2


def test_parse_plan_snapshots_consumed_config_collections() -> None:
    config = SheetConfig(
        header_detection_mode="auto",
        merge_strategy="first_only",
        column_renames={"raw": "clean"},
        type_hints={"amount": "currency"},
        drop_conditions=[{"column": "status", "value": "void"}],
    )
    structure = _structure(
        header_row=6,
        merged_ranges=[(1, 1, 1, 2)],
        hidden_rows=[2, 15],
        hidden_columns=[3],
        num_tables=2,
        table_ranges=[{"start_row": 1, "end_row": 10}],
    )

    plan = compile_parse_plan(config, structure, "xlsx")

    config.column_renames["raw"] = "changed"
    config.column_renames["new"] = "field"
    config.type_hints["amount"] = "text"
    config.type_hints["new"] = "number"
    config.drop_conditions[0]["column"] = "changed"
    config.drop_conditions.append({"column": "new", "value": "x"})
    structure.merged_ranges.clear()
    structure.hidden_rows.extend([3, 99])
    structure.hidden_columns.clear()
    structure.table_ranges[0]["end_row"] = 19
    structure.table_ranges.append({"start_row": 20, "end_row": 20})

    assert plan.column_renames == (("raw", "clean"),)
    assert plan.type_hints == (("amount", "currency"),)
    assert plan.drop_conditions == (("status", "void"),)
    assert plan.skip_rows == 4
    assert plan.skip_footer == 9
    assert plan.merge_strategy == MergeStrategy.FIRST_ONLY
    assert plan.ignore_hidden is True


def test_parse_plan_preserves_identity_sensitive_drop_condition_values() -> None:
    sentinel = object()

    plan = compile_parse_plan(
        SheetConfig(
            auto_detect=False,
            drop_conditions=[{"column": "status", "value": sentinel}],
        ),
        None,
        "xlsx",
    )

    assert plan.drop_conditions[0][1] is sentinel


@pytest.mark.parametrize("format_type", ["xlsx", "xlsm", "xltx", "xltm"])
def test_compile_parse_plan_requires_structure_for_auto_detect_ooxml(
    format_type: str,
) -> None:
    config = SheetConfig(auto_detect=True)

    assert requires_structure_analysis(config, format_type) is True
    with pytest.raises(ValueError):
        compile_parse_plan(config, None, format_type)


@pytest.mark.parametrize(
    ("format_type", "auto_detect", "expected_auto_header"),
    [
        ("xlsx", False, False),
        ("csv", True, True),
        ("xls", True, False),
    ],
)
def test_supplied_structure_is_ignored_when_analysis_is_not_required(
    format_type: str,
    auto_detect: bool,
    expected_auto_header: bool,
) -> None:
    config = SheetConfig(
        auto_detect=auto_detect,
        skip_rows=2,
        header_rows=3,
        skip_footer=4,
        merge_strategy="fill",
        include_hidden=False,
        locale=None,
    )
    irrelevant_structure = _structure(
        header_row=10,
        header_rows_count=2,
        header_confidence=1.0,
        merged_ranges=[],
        hidden_rows=[],
        hidden_columns=[],
        detected_locale="de_DE",
        num_tables=2,
        table_ranges=[{"start_row": 1, "end_row": 5}],
        suggested_skip_footer=99,
    )

    assert requires_structure_analysis(config, format_type) is False
    plan = compile_parse_plan(config, irrelevant_structure, format_type)

    assert (plan.skip_rows, plan.header_rows, plan.skip_footer) == (2, 3, 4)
    assert plan.merge_strategy == MergeStrategy.FILL
    assert plan.ignore_hidden is True
    assert plan.auto_detect_header is expected_auto_header
    assert (plan.decimal_separator, plan.thousands_separator) == (None, None)


def test_compile_parse_plan_treats_enums_and_raw_strings_equally() -> None:
    enum_config = SheetConfig(
        auto_detect=True,
        header_detection_mode=HeaderDetectionMode.AUTO,
        header_fallback=HeaderFallback.NONE,
        merge_strategy=MergeStrategy.FIRST_ONLY,
    )
    string_config = SheetConfig(
        auto_detect=True,
        header_detection_mode="auto",
        header_fallback="none",
        merge_strategy="first_only",
    )
    structure = _structure(header_confidence=0.2)

    assert requires_structure_analysis(enum_config, FormatType.XLSX) is True
    assert requires_structure_analysis(string_config, "xlsx") is True
    assert compile_parse_plan(enum_config, structure, FormatType.XLSX) == compile_parse_plan(
        string_config,
        structure,
        "xlsx",
    )


def test_resolve_table_config_handles_hidden_rows_and_empty_error() -> None:
    table = TableInfo(
        start_row=5,
        end_row=12,
        start_col=2,
        end_col=4,
        has_header=True,
        header_row=7,
        confidence=0.95,
    )
    structure = _structure(hidden_rows=[5, 8])

    resolved = resolve_table_config(SheetConfig(include_hidden=False), structure, table)
    assert resolved.cell_range == "B7:D12"
    assert resolved.skip_rows == 0
    assert resolved.header_rows == 1
    assert resolved.auto_detect is False
    assert resolved.header_detection_mode == HeaderDetectionMode.MANUAL

    manual = resolve_table_config(
        SheetConfig(auto_detect=False, skip_rows=1, header_rows=0, include_hidden=False),
        structure,
        table,
    )
    # Row 5 is hidden, so skipping 1 visible row jumps to physical row 7.
    assert manual.cell_range == "B7:D12"
    assert manual.header_rows == 0

    with pytest.raises(StructureError, match="No rows remain in the selected table"):
        resolve_table_config(
            SheetConfig(auto_detect=False, skip_rows=20),
            structure,
            table,
        )


def test_resolve_empty_selection_paths() -> None:
    # No-op when structure is absent or skip_footer is zero.
    plain = compile_parse_plan(SheetConfig(auto_detect=False), None, "xlsx")
    assert resolve_empty_selection(SheetConfig(auto_detect=False), None, plain) == (plain, None)

    # Predictably empty first table (title-only block followed by a confident second table)
    # returns the fallback immediately with no second retry.
    structure = _structure(
        data_end_row=15,
        header_row=1,
        header_rows_count=1,
        suggested_skip_footer=1,
        num_tables=2,
        table_ranges=[
            {"start_row": 1, "end_row": 1, "header_row": 1, "confidence": 0.9},
            {"start_row": 4, "end_row": 15, "header_row": 4, "confidence": 0.95},
        ],
    )
    cfg = SheetConfig()
    plan = compile_parse_plan(cfg, structure, "xlsx")
    primary, fallback = resolve_empty_selection(cfg, structure, plan)
    assert fallback is None
    assert primary.skip_rows == 3
    assert primary.header_rows == 1
    assert primary.skip_footer == 0
    assert primary.max_rows == 10  # rows 5..14 (trailing suggested footer row 15 trimmed)

    # Non-empty first table with second table candidate returns (bounded_primary, bounded_fallback).
    two_tables = _structure(
        data_end_row=20,
        header_row=1,
        header_rows_count=1,
        suggested_skip_footer=0,
        num_tables=2,
        table_ranges=[
            {"start_row": 1, "end_row": 6, "header_row": 1, "confidence": 0.9},
            {"start_row": 10, "end_row": 20, "header_row": 10, "confidence": 0.95},
        ],
    )
    plan2 = compile_parse_plan(cfg, two_tables, "xlsx")
    primary2, fallback2 = resolve_empty_selection(cfg, two_tables, plan2)
    assert primary2.max_rows == 5
    assert fallback2 is not None
    assert fallback2.skip_rows == 9
    assert fallback2.header_rows == 1
    assert fallback2.skip_footer == 0


def test_every_sheet_config_field_has_an_explicit_parse_plan_disposition() -> None:
    projected_or_consumed = {
        "skip_rows",
        "header_rows",
        "skip_footer",
        "cell_range",
        "column_renames",
        "type_hints",
        "include_hidden",
        "merge_strategy",
        "locale",
        "evaluate_formulas",
        "drop_regex",
        "drop_conditions",
        "normalize",
        "normalize_dates",
        "normalize_numbers",
        "normalize_whitespace",
        "use_extended_missing_list",
        "preserve_types",
        "ensure_type_consistency",
        "decimal_separator",
        "thousands_separator",
        "sanitize_column_names",
    }
    compiler_controls = {
        "auto_detect",
        "header_detection_mode",
        "header_confidence_threshold",
        "header_fallback",
    }
    detection_only_or_deferred = {
        "header_patterns",
        "multi_row_headers",
    }

    categorized = projected_or_consumed | compiler_controls | detection_only_or_deferred
    assert {field.name for field in fields(SheetConfig)} == categorized
