"""Generate the three-sheet input used by the parsing benchmarks."""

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


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    if args.output.exists():
        parser.error("Choose an unused output path")
    generate(args.output)
