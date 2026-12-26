"""Unit tests for CSVHandler."""

import pytest

from messy_xlsx.parsing import CSVHandler, ParseOptions

pytestmark = pytest.mark.contract


class TestCSVHandler:
    """Test CSV file parsing."""

    def test_can_handle_csv(self):
        """Test handler recognizes CSV format."""
        handler = CSVHandler()

        assert handler.can_handle("csv") is True
        assert handler.can_handle("tsv") is True
        assert handler.can_handle("xlsx") is False

    def test_parse_simple_csv(self, temp_dir):
        """Test parsing simple CSV file."""
        csv_file = temp_dir / "test.csv"
        csv_file.write_text("Name,Age,City\nAlice,30,NYC\nBob,25,LA\n")

        handler = CSVHandler()
        options = ParseOptions()

        df = handler.parse(csv_file, "Sheet1", options)

        assert list(df.columns) == ["Name", "Age", "City"]
        assert df.to_numpy().tolist() == [["Alice", 30, "NYC"], ["Bob", 25, "LA"]]

    def test_detect_delimiter(self, temp_dir):
        """Test delimiter detection."""
        # Tab-separated
        tsv_file = temp_dir / "test.tsv"
        tsv_file.write_text("Name\tAge\tCity\nAlice\t30\tNYC\n")

        handler = CSVHandler()
        options = ParseOptions()

        df = handler.parse(tsv_file, "Sheet1", options)

        assert df.to_dict("list") == {"Name": ["Alice"], "Age": [30], "City": ["NYC"]}

    def test_encoding_detection(self, temp_dir):
        """Test UTF-8 encoding."""
        csv_file = temp_dir / "test.csv"
        csv_file.write_text("Name,Value\nRené,123\n雪,456\n", encoding="utf-8")

        handler = CSVHandler()
        options = ParseOptions()

        df = handler.parse(csv_file, "Sheet1", options)

        assert df.to_dict("list") == {"Name": ["René", "雪"], "Value": [123, 456]}

    def test_get_sheet_names_csv(self, temp_dir):
        """Test CSV always returns single sheet."""
        csv_file = temp_dir / "test.csv"
        csv_file.write_text("A,B\n1,2\n")

        handler = CSVHandler()
        sheet_names = handler.get_sheet_names(csv_file)

        assert len(sheet_names) == 1
        assert sheet_names[0] == "Sheet1"


class TestCSVMetadataDetectionIntegration:
    """Test CSV metadata/header detection through MessyWorkbook."""

    def test_messy_csv_metadata_skipped(self, temp_dir):
        """Messy CSV with title/metadata rows should auto-detect the real header."""
        from messy_xlsx import MessyWorkbook

        csv_file = temp_dir / "messy_report.csv"
        # Metadata rows must have same delimiter so parser reads all columns
        csv_file.write_text(
            "Report: Sales,\nGenerated: 2024-01-01,\nName,Amount\nAlice,10\nBob,20\n"
        )

        with MessyWorkbook(csv_file) as wb:
            df = wb.to_dataframe()

            assert df.to_dict("list") == {"name": ["Alice", "Bob"], "amount": [10, 20]}

    def test_auto_detect_header_passed_to_csv(self, temp_dir):
        """Verify auto_detect_header flag reaches CSVHandler from MessyWorkbook."""
        from messy_xlsx import MessyWorkbook, SheetConfig

        csv_file = temp_dir / "simple.csv"
        csv_file.write_text("Report: Sales,\nName,Amount\nAlice,10\nBob,20\n")
        with MessyWorkbook(csv_file, sheet_config=SheetConfig(auto_detect=True)) as wb:
            assert wb.to_dataframe().to_dict("list") == {
                "name": ["Alice", "Bob"],
                "amount": [10, 20],
            }
        raw = SheetConfig(auto_detect=False, sanitize_column_names=False)
        with MessyWorkbook(csv_file, sheet_config=raw) as wb:
            df = wb.to_dataframe()
            assert df["Report: Sales"].tolist() == ["Name", "Alice", "Bob"]
            assert df.iloc[:, 1].tolist() == ["Amount", "10", "20"]


def test_single_column_not_split_by_alphabetic_sniffer_guess(tmp_path):
    path = tmp_path / "single.csv"
    path.write_text("description\nitem;a\nitem;b\nitem;c\nitem;d\nitem;e\n")
    df = CSVHandler().parse(path, None, ParseOptions())
    assert df.to_dict("list") == {"description": ["item;a", "item;b", "item;c", "item;d", "item;e"]}


def test_combined_header_rows_and_limits_are_applied_in_order(tmp_path):
    path = tmp_path / "multi.csv"
    path.write_text("Title\nSales,Sales\nUnits,Amount\n2,3\n4,5\n6,7\nTotal,15\n")
    for footer in (0, 1):
        options = ParseOptions(skip_rows=1, header_rows=2, max_rows=2, skip_footer=footer)
        df = CSVHandler().parse(path, None, options)
        assert list(df.columns) == ["Sales__Units", "Sales__Amount"]
        assert df.astype(int).values.tolist() == [[2, 3], [4, 5]]


def test_late_encoding_fallback_preserves_character_in_stream_and_path(tmp_path):
    import io

    data = ("name,amount\n" + "Alice,42\n" * 2000 + "René,11\n").encode("latin-1")
    path = tmp_path / "names.csv"
    path.write_bytes(data)
    for source in (path, io.BytesIO(data)):
        df = CSVHandler().parse(source, None, ParseOptions())
        assert df.to_dict("list") == {
            "name": ["Alice"] * 2000 + ["René"],
            "amount": [42] * 2000 + [11],
        }


def test_utf8_sample_can_end_inside_a_codepoint():
    import io

    prefix = "city,amount\n"
    text = "x" * (9999 - len(prefix)) + "東京"
    df = CSVHandler().parse(io.BytesIO(f"{prefix}{text},1\n".encode()), None, ParseOptions())
    assert df.to_dict("list") == {"city": [text], "amount": [1]}


def test_ragged_report_preamble_keeps_first_data_field():
    import io

    for title, sep in [("Report", ","), ("Exported by Ops", ";"), ("Sales Report", "\t")]:
        data = f"{title}\nName{sep}Amount\nAlice{sep}10\nBob{sep}20\n"
        df = CSVHandler().parse(
            io.BytesIO(data.encode()), None, ParseOptions(auto_detect_header=True)
        )
        assert df.to_dict("list") == {"Name": ["Alice", "Bob"], "Amount": [10, 20]}


def test_single_column_decimal_commas_do_not_create_an_index():
    import io

    data = io.BytesIO(b"amount\n0,22\n0,33\n")
    df = CSVHandler().parse(data, None, ParseOptions(auto_detect_header=True))
    assert df.to_dict("list") == {"amount": ["0,22", "0,33"]}


def test_cp1252_punctuation_survives_encoding_detection():
    import io

    for options in (ParseOptions(), ParseOptions(encoding="windows-1252")):
        data = io.BytesIO("name,price\nA,€12.50\n".encode("cp1252"))
        df = CSVHandler().parse(data, None, options)
        assert df.to_dict("list") == {"name": ["A"], "price": ["€12.50"]}


def test_csv_numeric_inference_can_be_disabled_to_preserve_identifiers(tmp_path):
    from messy_xlsx import read_excel

    path = tmp_path / "ids.csv"
    path.write_text("Code,Label\n000001,A\n000002,B\n")
    result = read_excel(path, normalize_numbers=False)
    assert result.to_dict("list") == {"code": ["000001", "000002"], "label": ["A", "B"]}


def test_unnamed_non_ascii_csv_streams():
    import io

    from messy_xlsx import MessyWorkbook, SheetConfig

    for encoding in ("utf-8", "utf-16"):
        stream = io.BytesIO("地区\t数量\n東京\t3\n北京\t4\n".encode(encoding))
        with MessyWorkbook(stream, sheet_config=SheetConfig(sanitize_column_names=False)) as book:
            assert book.format_type == "tsv"
            assert book.to_dataframe().to_dict("list") == {"地区": ["東京", "北京"], "数量": [3, 4]}


def test_headers_with_report_keywords_and_empty_fields_are_data_labels():
    import io

    for title in ("Report Date", "Generated ID", "Printed Qty", "Exported At", "Report Name"):
        data = f"{title},,Amount\nA,B,1\nC,D,2\n"
        df = CSVHandler().parse(
            io.BytesIO(data.encode()), None, ParseOptions(auto_detect_header=True)
        )
        assert df.columns[0] == title
        assert df.to_numpy().tolist() == [["A", "B", 1], ["C", "D", 2]]
    data = b"Report Date\n2026-05-06\n2026-05-07\n"
    df = CSVHandler().parse(io.BytesIO(data), None, ParseOptions(auto_detect_header=True))
    assert df.to_dict("list") == {"Report Date": ["2026-05-06", "2026-05-07"]}


def test_csv_consistent_records_below_title_and_quoted_delimiters():
    import io

    for title in ("Quarterly Sales\n", ""):
        data = title + 'Name;Amount;Note\n"Smith, Jane";1,50;"one,two\nthree"\nB;2,50;"x;y"\n'
        df = CSVHandler().parse(
            io.BytesIO(data.encode()), None, ParseOptions(auto_detect_header=True)
        )
        assert df.to_dict("list") == {
            "Name": ["Smith, Jane", "B"],
            "Amount": ["1,50", "2,50"],
            "Note": ["one,two\nthree", "x;y"],
        }


def test_tied_dialect_preserves_decimal_comma():
    import io

    data = io.BytesIO(b"ID;Q1,Q2\n1;3,50\n2;4,50\n")
    df = CSVHandler().parse(data, None, ParseOptions())
    assert df.to_dict("list") == {"ID": [1, 2], "Q1,Q2": ["3,50", "4,50"]}
