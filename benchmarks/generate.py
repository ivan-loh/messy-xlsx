"""Generate synthetic workbooks for the parsing benchmarks."""

import argparse
from pathlib import Path

from openpyxl import Workbook


def generate(path: Path) -> None:
    workbook = Workbook(write_only=True)
    for sheet_index in range(3):
        sheet = workbook.create_sheet(f"Data {sheet_index}")
        sheet.append(["Generated on: 2026-06-01"])
        sheet.append(
            ["region", "amount", "city", "description", "employees", "qty", "weight", "price"]
        )
        for i in range(5000):
            sheet.append(
                [
                    f"Region {i % 7}",
                    float(i) + 0.5,
                    f"City {i % 10}",
                    f"Entry {sheet_index}-{i}",
                    i % 100 + 1,
                    str(i),
                    i + 0.25,
                    str(i % 50 + 100),
                ]
            )
    workbook.save(path)
    workbook.close()


def generate_tables(path: Path) -> None:
    """Separate eight tables by two blank rows on one dimensionless sheet."""
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet("Blocks")
    for block in range(8):
        if block:
            sheet.append([])
            sheet.append([])
        sheet.append(
            ["sku", "item", "price", "qty", "rate", "category", "metric", "status", "location"]
        )
        for i in range(900):
            sheet.append(
                [
                    f"P{block:02d}{i:04d}",
                    f"Product {i}",
                    i + 0.5,
                    i + 1,
                    i + 0.75,
                    f"Line {block}",
                    i * 2,
                    "New",
                    "A",
                ]
            )
    workbook.save(path)
    workbook.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument("--layout", choices=("sheets", "tables"), default="sheets")
    args = parser.parse_args()
    if args.output.exists():
        parser.error("Choose an unused output path")
    if args.layout == "tables":
        generate_tables(args.output)
    else:
        generate(args.output)
