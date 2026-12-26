"""Contract and unit tests for DateNormalizer and workbook date normalization."""

from __future__ import annotations

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig
from messy_xlsx.normalization.dates import DateNormalizer

pytestmark = pytest.mark.contract


@pytest.mark.parametrize(
    ("column_name", "should_convert"),
    [
        # Date-like names convert Excel serials
        ("date", True),
        ("created_at", True),
        ("updated_time", True),
        ("birth_date", True),
        ("start_date", True),
        ("end_date", True),
        ("order_date", True),
        ("transaction_date", True),
        ("sales_date", True),
        ("expiration_date", True),
        ("entered_stage_datetime", True),
        ("orderDate", True),
        # Standalone temporal component & duration/non-date names stay numeric
        ("year", False),
        ("month", False),
        ("day", False),
        ("fiscal_year", False),
        ("birth_year", False),
        ("lead_time", False),
        ("cycle_time", False),
        ("days_outstanding", False),
        ("candidate", False),
        ("order_date_id", False),
        ("date_count", False),
        ("start_price", False),
        # Non-date numeric names stay numeric even in Excel serial range
        ("count", False),
        ("total", False),
        ("quantity", False),
        ("transaction_id", False),
        ("user_count", False),
        ("order_total", False),
        ("item_qty", False),
        ("price", False),
        ("amount", False),
        ("score", False),
        ("rank", False),
        ("age", False),
        ("total_transactions", False),
        ("unique_customers", False),
    ],
)
def test_column_name_controls_excel_serial_conversion(column_name, should_convert):
    """Numeric columns in realistic Excel serial range only convert when column name suggests a date."""
    df = pd.DataFrame({column_name: [45000, 45100, 45200]})
    result = DateNormalizer().normalize(df)

    assert pd.api.types.is_datetime64_any_dtype(result[column_name]) is should_convert
    if should_convert:
        assert result[column_name].tolist() == [
            pd.Timestamp(2023, 3, 15),
            pd.Timestamp(2023, 6, 23),
            pd.Timestamp(2023, 10, 1),
        ]
    else:
        assert result[column_name].tolist() == [45000, 45100, 45200]


def test_workbook_dates_integers_and_explicit_timestamp_hint(tmp_path):
    """End-to-end workbook check: ISO dates convert, counts/year/month stay numeric, TIMESTAMP hint overrides."""
    path = tmp_path / "dates_and_hints.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(
        [
            "Date",
            "order_date",
            "created_timestamp",
            "Total_Transactions",
            "year",
            "month",
            "serial",
        ]
    )
    ws.append(["2024-01-01", "2024-01-01", "2024-01-01 10:00:00", 211, 2024, 1, 45292])
    ws.append(["2024-01-02", "2024-01-02", "2024-01-02 11:00:00", 198, 2025, 2, 45293])
    wb.save(path)
    wb.close()

    with MessyWorkbook(path) as mwb:
        default_df = mwb.to_dataframe()
    assert default_df["date"].tolist() == [pd.Timestamp(2024, 1, 1), pd.Timestamp(2024, 1, 2)]
    assert default_df["order_date"].tolist() == [pd.Timestamp(2024, 1, 1), pd.Timestamp(2024, 1, 2)]
    assert default_df["created_timestamp"].tolist() == [
        pd.Timestamp(2024, 1, 1, 10),
        pd.Timestamp(2024, 1, 2, 11),
    ]
    assert default_df["total_transactions"].tolist() == [211, 198]
    assert default_df["year"].tolist() == [2024, 2025]
    assert default_df["month"].tolist() == [1, 2]
    assert default_df["serial"].tolist() == [45292, 45293]

    with MessyWorkbook(path, sheet_config=SheetConfig(type_hints={"serial": "TIMESTAMP"})) as mwb:
        hinted = mwb.to_dataframe()
    assert hinted["serial"].tolist() == [pd.Timestamp(2024, 1, 1), pd.Timestamp(2024, 1, 2)]


def test_text_date_formats_mixed_dates_and_non_date_guards():
    """Verify explicit hints, mixed-format fallback, pre-1900/post-2262 dates, and invalid rollback."""
    normalizer = DateNormalizer()

    # Pre-1900 and post-2262 ISO text dates convert cleanly under pandas 3 datetime64[us]
    wide_span = pd.DataFrame({"event_date": ["1850-05-01", "2024-06-15", "2300-01-01"]})
    parsed_span = normalizer.normalize(wide_span)
    assert pd.api.types.is_datetime64_any_dtype(parsed_span["event_date"])
    assert parsed_span["event_date"].dt.year.tolist() == [1850, 2024, 2300]

    # Mixed text date formats in a date-named column fall back to format="mixed"
    mixed = pd.DataFrame({"date": ["2024-01-01", "2024/01/02", "Jan 3, 2024"]})
    parsed_mixed = normalizer.normalize(mixed)
    assert parsed_mixed["date"].tolist() == [pd.Timestamp(2024, 1, d) for d in (1, 2, 3)]

    # Late non-date token past sample window rolls back the entire column without silent NaT creation
    late_invalid = pd.DataFrame({"event_date": ["2024-01-15"] * 25 + ["not-a-date"]})
    pd.testing.assert_frame_equal(normalizer.normalize(late_invalid), late_invalid)

    # Explicit TEXT/INTEGER hints skip conversion even on date-named columns
    hinted_skip = pd.DataFrame({"date": ["2024-01-01", "2024-01-02"], "due_date": [45292, 45293]})
    skipped = normalizer.normalize(
        hinted_skip, semantic_hints={"date": "TEXT", "due_date": "INTEGER"}
    )
    pd.testing.assert_frame_equal(skipped, hinted_skip)


def test_date_normalizer_edge_branches_and_helpers():
    """Cover empty/null/bool/numeric-object series and helper methods without mutating input."""
    normalizer = DateNormalizer()

    # All-null numeric, bool, all-null object, all-null string, numeric-in-object, numeric strings
    df = pd.DataFrame(
        {
            "empty_date": pd.Series([float("nan"), float("nan")], dtype="float64"),
            "flag_date": pd.Series([True, False], dtype="bool"),
            "null_obj_date": pd.Series([None, None], dtype=object),
            "null_str_date": pd.Series([None, None], dtype="string"),
            "num_obj_date": pd.Series([10, 20, "2024-01-01"], dtype=object),
            "num_str_date": pd.Series(["1000", "2100", "3200"], dtype="string"),
        }
    )
    snapshot = df.copy(deep=True)
    result = normalizer.normalize(df)
    pd.testing.assert_frame_equal(result, df)
    pd.testing.assert_frame_equal(df, snapshot)

    assert normalizer._is_numeric_date_candidate(pd.Series([True, False])) is False
    assert normalizer._text_date_format(pd.Series([1, 2, 3]), "date") is None
    assert normalizer._column_name_suggests_non_date("total_sales") is True
    assert normalizer._column_name_suggests_non_date("created_at") is False

    # _convert_text_dates with detected_format=None auto-detects and parses
    iso = pd.Series(["2024-03-01", "2024-03-02"])
    assert normalizer._convert_text_dates(iso).tolist() == [
        pd.Timestamp(2024, 3, 1),
        pd.Timestamp(2024, 3, 2),
    ]
    # Unparseable mixed fallback returns NaT series cleanly
    mixed_text = pd.Series(["2024-01-01", "Jan 2, 2024"])
    assert normalizer._convert_text_dates(mixed_text, detected_format=None).tolist() == [
        pd.Timestamp(2024, 1, 1),
        pd.Timestamp(2024, 1, 2),
    ]


def test_partial_dates_time_only_strings_small_ints_and_date_hints():
    """Guard against year-0001 partial dates, date.today() time-only strings, small-int serials, and verify DATE hints."""
    from messy_xlsx.normalization import NormalizationPipeline

    normalizer = DateNormalizer()

    # Partial month-year ("Jan-24") must not corrupt to year 0001; time-only must not stamp today's date
    for frame in (
        pd.DataFrame(
            {
                "report_date": ["Jan-24", "Feb-24", "Mar-24"],
                "event_time": ["14:30:00", "09:15:00", "23:45:00"],
            }
        ),
        pd.DataFrame(
            {
                "mixed_late_partial": ["2024-01-15"] * 22 + ["Jan-24"],
                "mixed_late_time": ["2024-01-15"] * 22 + ["14:30:00"],
            }
        ),
    ):
        res = normalizer.normalize(frame)
        for col in frame.columns:
            assert not pd.api.types.is_datetime64_any_dtype(res[col]), col
            assert res[col].tolist() == frame[col].tolist()

    # Unhinted small integers (e.g. years 1990/2024 or counts 100/200) must not become 1900s dates,
    # whereas an explicit TIMESTAMP hint still converts historical serials.
    small = pd.DataFrame({"due": [100, 200, 300], "birth_year": [1990, 1995, 2000]})
    unhinted = NormalizationPipeline().normalize(small)
    assert unhinted["due"].tolist() == [100, 200, 300]
    assert unhinted["birth_year"].tolist() == [1990, 1995, 2000]

    hinted = normalizer.normalize(
        pd.DataFrame(
            {"serial": [100, 200, 300], "custom_col": ["2024-01-01", "Jan 2, 2024", "2024/01/03"]}
        ),
        semantic_hints={"serial": "TIMESTAMP", "custom_col": "DATE"},
    )
    assert hinted["serial"].tolist() == [
        pd.Timestamp(1900, 4, 9),
        pd.Timestamp(1900, 7, 18),
        pd.Timestamp(1900, 10, 26),
    ]
    assert hinted["custom_col"].tolist() == [
        pd.Timestamp(2024, 1, 1),
        pd.Timestamp(2024, 1, 2),
        pd.Timestamp(2024, 1, 3),
    ]

    # Non-date names like birth_year / lead_time / candidate / days_outstanding survive NormalizationPipeline
    pipeline_df = pd.DataFrame(
        {
            "birth_year": [1985, 1990, 2000],
            "lead_time": [5, 10, 15],
            "candidate": [45000, 45001, 45002],
            "days_outstanding": [30, 60, 338],
            "order_date": ["2024-01-01", "Jan 2, 2024", "2024/01/03"],
            "expiration_date": ["2024-05-01", "May 2, 2024", "2024/05/03"],
        }
    )
    cleaned = NormalizationPipeline().normalize(pipeline_df)
    assert cleaned["birth_year"].tolist() == [1985, 1990, 2000]
    assert cleaned["lead_time"].tolist() == [5, 10, 15]
    assert cleaned["candidate"].tolist() == [45000, 45001, 45002]
    assert cleaned["days_outstanding"].tolist() == [30, 60, 338]
    assert pd.api.types.is_datetime64_any_dtype(cleaned["order_date"])
    assert pd.api.types.is_datetime64_any_dtype(cleaned["expiration_date"])
