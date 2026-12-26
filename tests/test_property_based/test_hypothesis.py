"""Generated inputs with expectations derived from the data written to the file."""

from __future__ import annotations

import csv
import io
import re
from copy import deepcopy
from io import BytesIO
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

import pandas as pd
import pytest
from hypothesis import example, given, settings
from hypothesis import strategies as st

from messy_xlsx import (
    MessyWorkbook,
    MessyXlsxError,
    SheetConfig,
    StructureInfo,
    read_excel,
    sanitize_column_name,
)
from messy_xlsx.cache import get_structure_cache
from messy_xlsx.parsing.parse_plan import compile_parse_plan

pytestmark = pytest.mark.contract

# Restrict only what XML 1.0 can represent. Numeric examples below are finite
# and within the precision of the writer. No parser errors count as success.
XML_CHAR = st.one_of(
    st.characters(min_codepoint=0x20, codec="utf-8", exclude_characters="\ufffe\uffff"),
    st.sampled_from(["\t", "\n", "\r"]),
)
TEXT = st.text(XML_CHAR, max_size=80)
COUNTS = st.integers(min_value=1, max_value=100)


@settings(max_examples=18, deadline=None)
@given(height=COUNTS, width=st.integers(1, 50), offset=st.integers(-1000, 1000))
def test_rectangular_data_preserves_order_and_values(literal_workbook, height, width, offset):
    headers = [f"Field {i}" for i in range(width)]
    rows = [[offset + i * width + j for j in range(width)] for i in range(height)]
    source = literal_workbook([headers, *rows])
    with MessyWorkbook(source) as book:
        frame = book.to_dataframe()
    expected = pd.DataFrame(rows, columns=[f"field_{i}" for i in range(width)])
    pd.testing.assert_frame_equal(frame, expected, check_exact=True)
    assert source.tell() == 1 and not source.closed


@settings(max_examples=30, deadline=None)
@given(text=TEXT, include_hidden=st.booleans())
@example(text="=1+2", include_hidden=True)
@example(text="=1+2", include_hidden=False)
@example(text="\t Total\n", include_hidden=True)
@example(text=" ", include_hidden=False)
@example(text="NA", include_hidden=True)
@example(text="#N/A", include_hidden=False)
@example(text="雪\r\nß", include_hidden=True)
@example(text="A\nB\rC\r\nD & <t>A1</t>", include_hidden=False)
def test_literal_text_survives_raw_read(literal_workbook, text, include_hidden):
    """Both native (include_hidden=True) and XML (include_hidden=False) readers preserve raw text."""
    source = literal_workbook([["Key", "Text"], [3, text], [4, "end"]])
    with MessyWorkbook(source) as book:
        frame = book.to_dataframe(
            config=SheetConfig(auto_detect=False, include_hidden=include_hidden, normalize=False)
        )
        cell = book.get_cell_by_ref("B2")
    assert frame["key"].tolist() == [3, 4]
    if text:
        assert frame["text"].tolist() == [text, "end"]
        assert cell.value == text
    else:
        assert pd.isna(frame.iat[0, 1]) and cell.value is None
    assert not cell.is_formula


@settings(max_examples=25, deadline=None)
@given(
    numbers=st.lists(
        st.one_of(
            st.just(0.0),
            st.floats(
                min_value=-1e100,
                max_value=1e100,
                allow_nan=False,
                allow_infinity=False,
                allow_subnormal=False,
            ).filter(lambda x: x == 0.0 or abs(x) >= 1e-100),
        ),
        min_size=1,
        max_size=20,
    )
)
@example(numbers=[float(2**53), 1.25, -1e-12, 1e15 + 0.5])
def test_numeric_cells_agree_with_saved_precision(literal_workbook, numbers):
    source = literal_workbook([["Amount"], *[[number] for number in numbers]])
    with MessyWorkbook(source) as book:
        frame = book.to_dataframe()
    assert pd.api.types.is_numeric_dtype(frame["amount"])
    assert frame["amount"].tolist() == pytest.approx(numbers, rel=1e-14, abs=0)


@settings(max_examples=25, deadline=None)
@given(
    data=st.lists(
        st.lists(st.one_of(st.none(), st.integers(-100000, 100000), TEXT), max_size=8),
        min_size=1,
        max_size=14,
    )
)
def test_ragged_rows_and_mixed_types_keep_their_coordinates(literal_workbook, data):
    width = max(map(len, data))
    headers = ["Key", *[f"Field {j}" for j in range(width)]]
    rows = [[i, *values] for i, values in enumerate(data)]
    source = literal_workbook([headers, *rows])
    with MessyWorkbook(source) as book:
        frame = book.to_dataframe(
            config=SheetConfig(
                auto_detect=False, include_hidden=True, normalize=False, sanitize_column_names=False
            )
        )
    assert frame.columns.tolist() == headers
    assert frame.shape == (len(rows), len(headers))
    for i, values in enumerate(rows):
        for j in range(len(headers)):
            expected = values[j] if j < len(values) else None
            actual = frame.iat[i, j]
            if expected is None or expected == "":
                assert pd.isna(actual), (i, j)
            else:
                assert actual == expected, (i, j)


@settings(deadline=None)
@given(name=st.one_of(st.none(), TEXT, st.integers()), limit=st.integers(1, 300))
@example(name=None, limit=1)
@example(name="!!!", limit=3)
def test_sanitizer_respects_requested_length_even_for_fallback_names(name, limit):
    clean = sanitize_column_name(name, max_length=limit)
    assert 1 <= len(clean) <= limit
    assert re.fullmatch("[a-z_][a-z0-9_]*", clean)


@pytest.mark.parametrize(
    "reserved", ["from", "group", "having", "limit", "order", "select", "where"]
)
def test_truncation_cannot_create_a_reserved_word(reserved):
    clean = sanitize_column_name(f"{reserved}Heading", max_length=len(reserved))
    assert clean != reserved
    assert 1 <= len(clean) <= len(reserved)


@settings(max_examples=15, deadline=None)
@given(
    stem=st.text(alphabet="abcdefghijklmnopqrstuvwxyz", min_size=1, max_size=16),
    repetitions=st.integers(2, 7),
    extension=st.sampled_from([0, 295, 302]),
)
def test_duplicate_and_truncated_names_keep_distinct_columns(
    literal_workbook, stem, repetitions, extension
):
    stem += "x" * extension
    labels = [stem, f"{stem}_1", *([stem.upper(), f" {stem} "] * repetitions)]
    values = list(range(len(labels)))
    with MessyWorkbook(literal_workbook([labels, values])) as book:
        frame = book.to_dataframe(config=SheetConfig(auto_detect=False))
        raw = book.to_dataframe(config=SheetConfig(auto_detect=False, sanitize_column_names=False))
    assert raw.columns.tolist() == labels
    assert frame.columns.is_unique
    assert all(re.fullmatch("[a-z_][a-z0-9_]{0,299}", name) for name in frame.columns)
    assert frame.values.tolist() == [values]


@pytest.mark.parametrize("limit", [0, -1])
def test_sanitizer_rejects_impossible_length_limits(limit):
    with pytest.raises(ValueError, match="max_length"):
        sanitize_column_name(None, max_length=limit)


@settings(max_examples=35, deadline=None)
@given(
    payload=st.binary(max_size=2048),
    filename=st.sampled_from(["fuzz.xlsx", "fuzz.xls", "fuzz.csv", None]),
)
@example(payload=b"PK\x03\x04broken-zip", filename="fuzz.xlsx")
@example(payload=b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1truncated-ole2", filename="fuzz.xls")
@example(
    payload=b"<html><body><table><tr><td>1</td></tr></table></body></html>", filename="fuzz.xls"
)
@example(payload=b"\xef\xbb\xbf\x00\x00\x00", filename="fuzz.csv")
@example(payload=b"", filename="fuzz.xlsx")
def test_adversarial_bytes_fuzz_raises_only_typed_errors_and_preserves_stream(payload, filename):
    """Arbitrary/malformed bytes never leak untyped exceptions or close/shift caller streams."""
    stream = BytesIO(payload)
    start_pos = min(3, len(payload))
    stream.seek(start_pos)
    try:
        with MessyWorkbook(stream, filename=filename) as wb:
            df = wb.to_dataframe()
            assert isinstance(df, pd.DataFrame)
    except MessyXlsxError:
        pass
    assert not stream.closed
    assert stream.tell() == start_pos


@settings(max_examples=25, deadline=None)
@given(
    target_member=st.sampled_from(
        ["[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/worksheets/sheet1.xml"]
    ),
    mutation=st.sampled_from(["truncate", "corrupt_xml", "empty", "dtd", "garbage"]),
    cut_ratio=st.floats(min_value=0.05, max_value=0.95),
)
def test_mutated_ooxml_fuzz_raises_only_typed_errors_and_preserves_stream(
    literal_workbook, target_member, mutation, cut_ratio
):
    """Mutated OOXML archives either recover cleanly or raise MessyXlsxError while keeping stream intact."""
    valid = literal_workbook([["Item", "Count"], ["Alpha", 10], ["Beta", 20]])
    mutated = BytesIO()
    with ZipFile(valid) as src, ZipFile(mutated, "w", compression=ZIP_DEFLATED) as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == target_member:
                if mutation == "truncate":
                    data = data[: max(1, int(len(data) * cut_ratio))]
                elif mutation == "corrupt_xml":
                    data = data.replace(b">", b"<>", 1)
                elif mutation == "empty":
                    data = b""
                elif mutation == "dtd":
                    data = b"<!DOCTYPE x [<!ENTITY a 'boom'>]>" + data
                elif mutation == "garbage":
                    data = b"\x00\xff\xfenot-xml"
            dst.writestr(name, data)
    mutated.seek(4)
    try:
        df = read_excel(mutated)
        assert isinstance(df, pd.DataFrame)
    except MessyXlsxError:
        pass
    assert not mutated.closed
    assert mutated.tell() == 4


# Default pandas.read_csv NA tokens reachable from the Hypothesis CSV text alphabet.
_CSV_DEFAULT_NA_TOKENS = frozenset({"na", "n/a", "nan", "null", "none"})


@settings(max_examples=25, deadline=None)
@given(
    delimiter=st.sampled_from([",", ";", "\t"]),
    encoding=st.sampled_from(["utf-8", "utf-8-sig", "latin-1"]),
    rows=st.lists(
        st.tuples(
            st.text(
                alphabet="abcdefghijklmnopqrstuvwxyz0123456789 ,;\"'é", min_size=1, max_size=16
            ).filter(lambda s: s.lower() not in _CSV_DEFAULT_NA_TOKENS),
            st.integers(-5000, 5000),
        ),
        min_size=2,
        max_size=10,
    ),
)
def test_csv_adversarial_quoting_and_encoding_round_trip(delimiter, encoding, rows):
    """Quoted CSV fields containing delimiters/quotes/accents round-trip across encodings."""
    text_buf = io.StringIO()
    writer = csv.writer(text_buf, delimiter=delimiter, quoting=csv.QUOTE_ALL, lineterminator="\n")
    writer.writerow(["Label", "Qty"])
    for label, qty in rows:
        writer.writerow([label, qty])
    raw = text_buf.getvalue().encode(encoding)
    stream = BytesIO(raw)
    stream.seek(2)

    with MessyWorkbook(stream, filename="roundtrip.csv") as wb:
        df = wb.to_dataframe(
            config=SheetConfig(
                auto_detect=False,
                normalize=False,
                normalize_numbers=False,
                sanitize_column_names=False,
            )
        )
    assert list(df.columns) == ["Label", "Qty"]
    assert df["Label"].tolist() == [label for label, _ in rows]
    assert [int(v) for v in df["Qty"].tolist()] == [qty for _, qty in rows]
    assert not stream.closed
    assert stream.tell() == 2


@settings(max_examples=12, deadline=None)
@given(
    meta_rows=st.integers(0, 3),
    data_rows=st.integers(2, 8),
)
def test_cold_vs_warm_structure_cache_determinism(literal_workbook, meta_rows, data_rows):
    """Cold and warm StructureCache runs yield identical StructureInfo and DataFrames."""
    from pathlib import Path

    prefix = [[f"Metadata {i}"] for i in range(meta_rows)]
    rows = [[f"item_{i}", i * 10] for i in range(data_rows)]
    source = literal_workbook([*prefix, ["Name", "Amount"], *rows])
    with TemporaryDirectory() as tmp:
        path = Path(tmp) / f"cache_{meta_rows}_{data_rows}.xlsx"
        path.write_bytes(source.getvalue())

        get_structure_cache().clear()
        with MessyWorkbook(path) as cold_wb:
            cold_structure = cold_wb.get_structure("Sheet")
            cold_df = cold_wb.to_dataframe("Sheet")
        with MessyWorkbook(path) as warm_wb:
            warm_structure = warm_wb.get_structure("Sheet")
            warm_df = warm_wb.to_dataframe("Sheet")

    assert warm_structure == cold_structure
    pd.testing.assert_frame_equal(warm_df, cold_df, check_exact=True)


@settings(deadline=None)
@given(
    skip_rows=st.integers(0, 10),
    header_rows=st.integers(0, 3),
    skip_footer=st.integers(0, 5),
    mode=st.sampled_from(["smart", "auto", "manual"]),
    fallback=st.sampled_from(["first_row", "none"]),
    include_hidden=st.booleans(),
    format_type=st.sampled_from(["xlsx", "xlsm", "xls", "csv"]),
    locale=st.sampled_from([None, "auto", "en_US", "de_DE", "fr_FR", "de_CH"]),
    header_row=st.one_of(st.none(), st.integers(1, 10)),
    confidence=st.floats(min_value=0.0, max_value=1.0),
)
def test_compile_parse_plan_invariants(
    skip_rows,
    header_rows,
    skip_footer,
    mode,
    fallback,
    include_hidden,
    format_type,
    locale,
    header_row,
    confidence,
):
    """Pure compile_parse_plan never mutates inputs, preserves bounds, and honors manual mode."""
    config = SheetConfig(
        skip_rows=skip_rows,
        header_rows=header_rows,
        skip_footer=skip_footer,
        header_detection_mode=mode,
        header_fallback=fallback,
        include_hidden=include_hidden,
        locale=locale,
        type_hints={"code": "STRING"},
    )
    structure = StructureInfo(
        data_start_row=1,
        data_end_row=25,
        data_start_col=1,
        data_end_col=4,
        header_row=header_row,
        header_rows_count=1 if header_row is not None else 0,
        header_confidence=confidence,
        hidden_rows=[2, 12],
        detected_locale="de_DE",
        suggested_skip_footer=2,
    )
    cfg_before = deepcopy(config)
    struct_before = deepcopy(structure)

    plan = compile_parse_plan(config, structure, format_type)

    assert config == cfg_before
    assert structure == struct_before
    assert plan.skip_rows >= 0
    assert plan.header_rows >= 0
    assert plan.skip_footer >= 0
    if mode == "manual":
        assert (plan.skip_rows, plan.header_rows) == (skip_rows, header_rows)
    if plan.decimal_separator and plan.thousands_separator:
        assert plan.decimal_separator != plan.thousands_separator
    opts1, opts2 = plan.to_parse_options(), plan.to_parse_options()
    assert opts1 == opts2 and opts1 is not opts2
