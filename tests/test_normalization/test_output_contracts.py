"""The public readers should agree on the meaning of equivalent text cells."""

import csv
from datetime import date, datetime
from io import BytesIO, StringIO

import pandas as pd
import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

from messy_xlsx import (
    MessyWorkbook,
    MultiSheetParser,
    SheetConfig,
    read_all_sheets,
    read_excel,
    read_excel_tables,
)

pytestmark = pytest.mark.contract


def _exports(literal_workbook, rows):
    yield literal_workbook(rows)
    text = StringIO(newline="")
    csv.writer(text).writerows(rows)
    yield BytesIO(text.getvalue().encode())


@pytest.mark.parametrize(
    ("options", "expected"),
    [
        ({"locale": "de_DE"}, [1234, -12345, 67000]),
        ({"thousands_separator": "."}, [1234, -12345, 67000]),
        ({"decimal_separator": ",", "thousands_separator": "."}, [1234, -12345, 67000]),
        ({"locale": "en_US"}, [1.234, -12.345, 67.0]),
    ],
)
def test_grouping_survives_numeric_looking_text(literal_workbook, options, expected):
    literals = ["1.234", "-12.345", "67.000"]
    rows = [["Code", "Amount"], *[[value, value] for value in literals]]
    for source in _exports(literal_workbook, rows):
        frame = read_excel(source, auto_detect=False, type_hints={"Code": "TEXT"}, **options)
        assert frame["code"].tolist() == literals
        assert frame["amount"].tolist() == expected


@pytest.mark.parametrize("footer", [False, True])
def test_grouped_csv_preserves_neighboring_columns_and_skips_footer(footer):
    source = (
        b"Amount,Enabled,Scaled,Label,Posted\n"
        b"1.230,TRUE,1e2,001.230,31.12.2024\n"
        b"12.345,FALSE,2e2,012.345,27.11.2024\n"
    )
    if footer:
        source += b'"Total\nline",ignored,ignored,ignored,ignored\n'
    result = read_excel(
        BytesIO(source),
        auto_detect=False,
        locale="de_DE",
        skip_footer=int(footer),
        type_hints={"Label": "TEXT"},
        normalize_dates=False,
    )
    assert result["amount"].tolist() == [1230, 12345]
    assert result["enabled"].tolist() == [True, False]
    assert pd.api.types.is_bool_dtype(result["enabled"])
    assert result["scaled"].tolist() == [100, 200]
    assert result["label"].tolist() == ["001.230", "012.345"]
    assert result["posted"].tolist() == ["31.12.2024", "27.11.2024"]


def test_csv_grouping_only_applies_when_normalizing_numbers():
    source = BytesIO(b"Code,Amount\na,1.230\nb,12.345\n")
    with MessyWorkbook(source) as book:
        for switches, expected in (
            ({"normalize_numbers": False}, ["1.230", "12.345"]),
            ({"normalize": False}, [1.23, 12.345]),
            ({}, [1230, 12345]),
        ):
            config = SheetConfig(auto_detect=False, locale="de_DE", **switches)
            assert book.to_dataframe(config=config)["amount"].tolist() == expected


@settings(max_examples=16, deadline=None)
@given(
    records=st.lists(
        st.tuples(
            st.integers(2**53 + 1, 2**63 - 1),
            st.integers(1000, 999999),
            st.dates(date(1980, 1, 1), date(2050, 12, 31)),
        ),
        min_size=6,
        max_size=10,
        unique_by=lambda row: row[0],
    ),
    order=st.permutations(range(4)),
    dialect=st.sampled_from([("de_DE", ".", "€"), ("de_CH", "'", "CHF"), ("en_US", ",", "$")]),
    literal_dates=st.booleans(),
    with_currency=st.booleans(),
)
def test_column_permutations_preserve_typed_records_across_formats(
    literal_workbook, records, order, dialect, literal_dates, with_currency
):
    locale, grouping, symbol = dialect
    labels = ["Record Key", "Charge", "Posted", "Reference"]
    rows = [labels]
    expected = []
    for i, (number, amount, day) in enumerate(records):
        key = f"{number:024d}"
        price = (symbol if with_currency else "") + f"{amount:,}".replace(",", grouping)
        literal = day.isoformat() if literal_dates else price
        if i == len(records) - 1:
            # A non-date or non-number must keep the entire mixed column literal.
            literal = "under review"
        rows.append(
            [key, " NA " if i == 1 else price, "N/A" if i == 2 else day.isoformat(), literal]
        )
        expected.append(
            [
                key,
                None if i == 1 else amount,
                None if i == 2 else datetime.combine(day, datetime.min.time()),
                literal,
            ]
        )

    reference = pd.DataFrame(expected, columns=labels).iloc[:, order]
    for source in _exports(literal_workbook, [[row[j] for j in order] for row in rows]):
        result = read_excel(
            source,
            auto_detect=False,
            sanitize_column_names=False,
            locale=locale,
            type_hints={"Record Key": "VARCHAR(24)"},
        )
        pd.testing.assert_frame_equal(result, reference, check_exact=True)


def test_per_read_hints_can_swap_identical_columns_without_leaking(literal_workbook):
    codes = ["00042", "00073"]
    dates = ["2024-02-29", "2024-03-01"]
    stamps = [pd.Timestamp(2024, 2, 29), pd.Timestamp(2024, 3, 1)]
    notes = ["  A\tB ", " C  D "]
    markers = ["-", "?"]
    rows = [["Receipt", "Units", "Date", "Period", "State", "Note"]]
    rows.extend(zip(codes, codes, dates, dates, markers, notes, strict=True))
    default = SheetConfig(auto_detect=False, type_hints={"Receipt": "TEXT", "Date": "STRING"})
    swapped = SheetConfig(
        auto_detect=False,
        type_hints={"Units": "TEXT", "Period": "STRING"},
        normalize_whitespace=False,
        use_extended_missing_list=True,
    )
    original = pd.DataFrame(
        {
            "receipt": codes,
            "units": [42, 73],
            "date": dates,
            "period": stamps,
            "state": markers,
            "note": ["A B", "C D"],
        }
    )
    alternate = pd.DataFrame(
        {"receipt": [42, 73], "units": codes, "date": stamps, "period": dates, "note": notes}
    )
    for source in _exports(literal_workbook, rows):
        with MessyWorkbook(source, sheet_config=default) as book:
            pd.testing.assert_frame_equal(book.to_dataframe(), original)
            pd.testing.assert_frame_equal(book.to_dataframe(config=swapped), alternate)
            pd.testing.assert_frame_equal(book.to_dataframe(), original)


@pytest.mark.parametrize("sanitize", [True, False])
def test_text_hints_match_output_names_before_number_and_date_parsing(literal_workbook, sanitize):
    rows = [
        ["Part Name", "Part-Name", "Ship Date", "Units"],
        ["001", "002", "2024-01-31", "004"],
        ["012", "013", "2024-02-29", "005"],
    ]
    hints = {"part_name_1": "VARCHAR(12)", "ship_date": "TEXT"}
    for source in _exports(literal_workbook, rows):
        frame = read_excel(
            source, auto_detect=False, type_hints=hints, sanitize_column_names=sanitize
        )
        assert frame.columns.tolist() == (
            ["part_name", "part_name_1", "ship_date", "units"] if sanitize else rows[0]
        )
        assert frame.values.tolist() == [[1, "002", "2024-01-31", 4], [12, "013", "2024-02-29", 5]]
    assert hints == {"part_name_1": "VARCHAR(12)", "ship_date": "TEXT"}


def test_literal_header_owns_its_hint_even_when_an_alias_collides(literal_workbook):
    rows = [
        ["Unit Value", "unit_value", "Item ID"],
        ["001", "002", "003"],
        ["004", "005", "006"],
    ]
    hints = {"unit_value": "TEXT", "item_id": "TEXT", "Item ID": "INTEGER"}
    for source in _exports(literal_workbook, rows):
        frame = read_excel(source, auto_detect=False, type_hints=hints)
        assert frame.to_dict("list") == {
            "unit_value": [1, 4],
            "unit_value_1": ["002", "005"],
            "item_id": [3, 6],
        }


def test_duplicate_original_headers_allow_individual_hints(literal_workbook):
    rows = [["Detail", "Unused", "Detail"], ["001", None, "002"], ["003", None, "004"]]
    source = literal_workbook(rows)
    with MessyWorkbook(source) as book:
        for sanitize in [False, True]:
            options = SheetConfig(
                auto_detect=False, type_hints={"detail_1": "TEXT"}, sanitize_column_names=sanitize
            )
            result = book.to_dataframe(config=options)
            assert result.columns.tolist() == (
                ["detail", "detail_1"] if sanitize else ["Detail", "Detail"]
            )
            assert result.values.tolist() == [[1, "002"], [3, "004"]]
        both = book.to_dataframe(
            config=SheetConfig(auto_detect=False, type_hints={"Detail": "TEXT"})
        )
        assert both.values.tolist() == [["001", "002"], ["003", "004"]]


@pytest.mark.parametrize("dominant", ["1,234.56", "1.234,56"])
def test_column_decimals_override_automatic_sheet_locale_across_readers(
    literal_workbook, tmp_path, dominant
):
    rows = [["Record ID", "Major", "US", "Euro", "Fraction", "Mixed"]]
    for i in range(1, 7):
        rows.append(
            [
                f"{i:03d}",
                dominant,
                f"{i},234.56",
                f"{i}.234,56",
                f"{i},2",
                f"{i}.5" if i % 2 else f"{i},5",
            ]
        )
    path = tmp_path / "mixed.xlsx"
    path.write_bytes(literal_workbook(rows).getvalue())
    numbers = [1000 * n + 234.56 for n in range(1, 7)]
    expected = pd.DataFrame(
        {
            "record_id": [f"{n:03d}" for n in range(1, 7)],
            "major": [1234.56] * 6,
            "us": numbers,
            "euro": numbers,
            "fraction": [n + 0.2 for n in range(1, 7)],
            "mixed": [n + 0.5 for n in range(1, 7)],
        }
    )
    with MultiSheetParser(path).open_views() as views:
        (view,) = views
    (table,) = read_excel_tables(path)
    for frame in [read_excel(path), read_all_sheets(path)["Sheet"], view.normalized, table]:
        pd.testing.assert_frame_equal(frame, expected, check_exact=True)


@pytest.mark.parametrize(
    "overrides", [{"locale": "de_DE"}, {"decimal_separator": ",", "thousands_separator": "."}]
)
def test_explicit_separators_override_even_mixed_column_evidence(literal_workbook, overrides):
    rows = [["Label", "Mixed", "Plain"], ["A", "1,25", "1.50"], ["B", "2.35", "3.25"]]
    config = SheetConfig(**overrides)
    with MessyWorkbook(literal_workbook(rows)) as book:
        (table,) = book.get_sheet("Sheet").tables
        for frame in [book.to_dataframe(config=config), table.to_dataframe(config=config)]:
            assert frame["mixed"].tolist() == [1.25, 235]
            assert frame["plain"].tolist() == [150, 325]


def test_ambiguous_grouping_uses_sheet_convention_in_tables(literal_workbook):
    rows = [["Label", "Amount", "Grouped"], ["A", "1.234,56", "1.234"], ["B", "9,75", "9.000"]]
    source = literal_workbook(rows)
    (table,) = read_excel_tables(source)
    for frame in [read_excel(source), table]:
        assert frame["grouped"].tolist() == [1234, 9000]
        assert frame["amount"].tolist() == [1234.56, 9.75]


@pytest.mark.parametrize("blank", [None, "  NIL  "])
@pytest.mark.parametrize("dropped", ["Part Name", "part_name"])
@pytest.mark.parametrize("alias", ["part_name", "part_name_1"])
def test_sanitized_hints_follow_surviving_columns(literal_workbook, blank, dropped, alias):
    rows = [
        [dropped, "Part-Name", "Part.Name", "Qty"],
        [blank, "002", "004", "05"],
        [blank, "003", "006", "07"],
    ]
    expected = {
        "part_name": ["002", "003"] if alias == "part_name" else [2, 3],
        "part_name_1": ["004", "006"] if alias == "part_name_1" else [4, 6],
        "qty": [5, 7],
    }
    for source in _exports(literal_workbook, rows):
        result = read_excel(source, auto_detect=False, type_hints={alias: "TEXT"})
        assert result.to_dict("list") == expected


@pytest.mark.parametrize("label", ["Zipcode", "postalcode", "Item ID"])
@pytest.mark.parametrize("padding", ["\u00a0", "\u2009", "\u3000"])
def test_preserve_padded_identifiers_with_unicode_spaces(literal_workbook, label, padding):
    padded = f"{padding}001{padding}"
    source = literal_workbook([[label, "Qty"], [padded, "03"], ["2", "04"]])
    for clean in (False, True):
        result = read_excel(source, auto_detect=False, normalize_whitespace=clean)
        assert result.iloc[:, 0].tolist() == ["001" if clean else padded, "2"]
        assert result["qty"].tolist() == [3, 4]


@pytest.mark.parametrize(
    "amount, ambiguous, expected",
    [("1.234,56", "3.456", 3456), ("1,234.56", "3.456", 3.456)],
)
def test_mixed_column_uses_sheet_fallback_for_ambiguous_tokens(
    literal_workbook, amount, ambiguous, expected
):
    rows = [["Amount", "Mixed"], [amount, "1.234,56"], [amount, "2.34"], [amount, ambiguous]]
    source = literal_workbook(rows)
    (table,) = read_excel_tables(source)
    for frame in [read_excel(source), table]:
        assert frame["mixed"].tolist() == [1234.56, 2.34, expected]
