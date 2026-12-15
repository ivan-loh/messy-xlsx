"""The public readers should agree on the meaning of equivalent text cells."""

import csv
from datetime import date, datetime
from io import BytesIO, StringIO

import pandas as pd
import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

from messy_xlsx import MessyWorkbook, SheetConfig, read_excel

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
