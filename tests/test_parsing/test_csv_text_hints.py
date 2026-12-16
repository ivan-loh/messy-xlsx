"""Explicit text hints must reach the CSV reader before inference."""

import csv
import io

import pandas as pd
import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

from messy_xlsx import MessyWorkbook, SheetConfig, read_excel

pytestmark = pytest.mark.contract


@pytest.mark.parametrize("hint", ["TEXT", "String", "VARCHAR", "varchar(24)", "CHAR"])
@pytest.mark.parametrize("footer", [0, 1])
def test_csv_hints_preserve_text_without_disabling_numeric_columns(tmp_path, hint, footer):
    path = tmp_path / "orders.csv"
    path.write_text(
        'Order ID,Period,Qty\n"000122",2026-05-03,3\n000123,2026-06-03,4\n'
        + ("Total,,7\n" if footer else "")
    )
    frame = read_excel(
        path,
        type_hints={"Order ID": hint, "Period": hint},
        skip_footer=footer,
    )
    assert frame["order_id"].tolist() == ["000122", "000123"]
    assert frame["period"].tolist() == ["2026-05-03", "2026-06-03"]
    assert frame["qty"].tolist() == [3, 4]
    assert pd.api.types.is_integer_dtype(frame["qty"])


def test_csv_per_read_hints_preserve_late_padded_ids_without_leaking():
    rows = "id\tqty\n" + "123\t1\n" * 5000 + "0000123\t2\n9007199254740993\t3\n"
    with MessyWorkbook(io.BytesIO(rows.encode()), filename="orders.tsv") as book:
        plain = book.to_dataframe()
        hinted = book.to_dataframe(config=SheetConfig(type_hints={"id": "TEXT"}))
        again = book.to_dataframe()
    pd.testing.assert_frame_equal(plain, again)
    assert hinted["id"].tolist() == ["123"] * 5000 + ["0000123", "9007199254740993"]
    assert hinted["qty"].tolist() == [1] * 5000 + [2, 3]
    assert plain["id"].tolist() == [123] * 5001 + [9007199254740993]


@pytest.mark.parametrize(
    "headers,header_rows,name",
    [("", 0, "col_0"), ("Item,Sale\nCode,Qty\n", 2, "Item__Code")],
)
def test_csv_generated_column_names_respect_hints(tmp_path, headers, header_rows, name):
    path = tmp_path / "items.csv"
    path.write_text(headers + "00012,5\n00013,6\n")
    frame = read_excel(path, header_rows=header_rows, type_hints={name: "TEXT"})
    assert frame.iloc[:, 0].tolist() == ["00012", "00013"]
    assert frame.iloc[:, 1].tolist() == [5, 6]


def test_csv_numbers_off_and_null_policy_take_precedence_over_hints(tmp_path):
    path = tmp_path / "padded.csv"
    path.write_text("id,qty\n000012,003\nNA,004\n")
    result = read_excel(path, type_hints={"id": "TEXT"}, normalize_numbers=False)
    assert result["id"].iloc[0] == "000012"
    assert pd.isna(result["id"].iloc[1])
    assert result["qty"].tolist() == ["003", "004"]


@settings(max_examples=32, deadline=None)
@given(
    data=st.data(),
    delimiter=st.sampled_from([",", "\t", ";", "|"]),
    quoting=st.sampled_from([csv.QUOTE_ALL, csv.QUOTE_MINIMAL]),
    terminator=st.sampled_from(["\r\n", "\n"]),
    count=st.integers(1, 7),
    width=st.integers(1, 5),
    footer=st.booleans(),
    hint=st.sampled_from(["TEXT", "varchar(32)", "STRING", "CHAR"]),
)
def test_csv_writer_round_trip_with_text_hints(
    data, delimiter, quoting, terminator, count, width, footer, hint
):
    """Header and field positions survive quoting and numeric inference."""
    fields = [f"Label {i}" for i in range(width)]
    columns = ["Account ID", *fields, "Quantity"]
    rows = []
    text = st.text(alphabet='a3 你Ωé🚚,;\t|"\n', max_size=25)
    for i in range(count):
        identifier = f"{data.draw(st.integers(0, 10**18)):022d}"
        notes = [f"行{data.draw(text)}" for _ in fields]
        if i == 0:
            notes[-1] += f'{delimiter}"quoted"\n次'
        rows.append([identifier, *notes, data.draw(st.integers(0, 10**6))])

    encoded = io.StringIO(newline="")
    writer = csv.writer(encoded, delimiter=delimiter, quoting=quoting, lineterminator=terminator)
    writer.writerow(columns)
    writer.writerows(rows)
    if footer:
        writer.writerow(["Total", *([""] * width), sum(row[-1] for row in rows)])

    source = io.BytesIO(encoded.getvalue().encode("utf-8"))
    config = SheetConfig(
        type_hints=dict.fromkeys(columns[:-1], hint),
        normalize_whitespace=False,
        sanitize_column_names=False,
        skip_footer=int(footer),
    )
    filename = "report.tsv" if delimiter == "\t" else "report.csv"
    with MessyWorkbook(source, filename=filename, sheet_config=config) as book:
        result = book.to_dataframe()
    pd.testing.assert_frame_equal(result, pd.DataFrame(rows, columns=columns))


@pytest.mark.parametrize("encoding", ["utf-8-sig", "utf-16"])
@pytest.mark.parametrize("footer", [0, 1])
def test_alias_after_preamble_and_quoted_header_needs_one_parse(monkeypatch, encoding, footer):
    data = 'Report: export\r\n"Item,\nLabel",Qty\r\n001,2\r\n002,3\r\n'
    if footer:
        data += "Total,5\r\n"
    source = io.BytesIO(data.encode(encoding))
    source.seek(3)
    parse = pd.read_csv
    calls = []

    def record(*args, **kwargs):
        calls.append(kwargs.get("nrows"))
        return parse(*args, **kwargs)

    monkeypatch.setattr(pd, "read_csv", record)
    with MessyWorkbook(source, filename="data.csv") as workbook:
        frame = workbook.to_dataframe(
            config=SheetConfig(type_hints={"item_label": "TEXT"}, skip_footer=footer)
        )
    assert frame.to_dict("list") == {"item_label": ["001", "002"], "qty": [2, 3]}
    assert calls == [None]
    assert source.tell() == 3 and not source.closed


@pytest.mark.parametrize("banner", ["", "a" * 70000 + ",\n"], ids=["ordinary", "late-header"])
def test_pandas_duplicate_csv_headers_keep_independent_aliases(banner):
    source = io.BytesIO((banner + "Label,Label,Units\n001,002,003\n004,005,006\n").encode())
    frame = read_excel(
        source,
        auto_detect=False,
        skip_rows=int(bool(banner)),
        type_hints={"label_1": "TEXT"},
    )
    assert frame.to_dict("list") == {"label": [1, 4], "label_1": ["002", "005"], "units": [3, 6]}


@pytest.mark.parametrize("delimiter", ["\t", ";", "|"])
def test_late_header_dialect_ignores_punctuation_in_skipped_banner(delimiter):
    data = "Report," + "a" * 8200 + "\n"
    data += f"Part Name{delimiter}Units\n001{delimiter}3\n004{delimiter}5\n"
    frame = read_excel(
        io.BytesIO(data.encode()), auto_detect=False, skip_rows=1, type_hints={"part_name": "TEXT"}
    )
    assert frame.to_dict("list") == {"part_name": ["001", "004"], "units": [3, 5]}


@pytest.mark.parametrize(
    "first,hint,expected",
    [("Unit Price", "part_name", 1), ("Part Name", "qty", 1), ("Part Name", "part_name", 2)],
)
def test_csv_retries_only_when_dropping_a_column_moves_a_text_hint(
    monkeypatch, first, hint, expected
):
    source = io.BytesIO(f"{first},Part-Name,Qty\n,001,3\n,002,4\n".encode())
    parse = pd.read_csv
    calls = []

    def record(*args, **kwargs):
        calls.append(kwargs.get("dtype"))
        return parse(*args, **kwargs)

    monkeypatch.setattr(pd, "read_csv", record)
    result = read_excel(source, auto_detect=False, type_hints={hint: "TEXT"})
    assert len(calls) == expected
    assert result["qty"].tolist() == (["3", "4"] if hint == "qty" else [3, 4])
    assert result["part_name"].tolist() == (["001", "002"] if hint == "part_name" else [1, 2])
