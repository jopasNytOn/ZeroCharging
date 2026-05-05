#!/usr/bin/env python3
"""Count zero charging occurrences per charger label from an XLSX file.

Rules:
- Use column D as the numeric value to check for zero.
- Include only rows where column E is exactly "Charging transaction".
- Group and count matches by column G (charger label).
"""

from __future__ import annotations

import argparse
import sys
from collections import Counter
from pathlib import Path
from typing import Any

try:
    from openpyxl import load_workbook
except ImportError as exc:  # pragma: no cover
    print(
        "Error: openpyxl is not installed. Install it with: pip install openpyxl",
        file=sys.stderr,
    )
    raise SystemExit(1) from exc


def is_zero(value: Any) -> bool:
    """Return True if a cell value represents numeric zero."""
    if value is None:
        return False

    if isinstance(value, (int, float)):
        return float(value) == 0.0

    if isinstance(value, str):
        text = value.strip().replace(",", ".")
        if not text:
            return False
        try:
            return float(text) == 0.0
        except ValueError:
            return False

    return False


def count_zero_charging_occurrences(xlsx_path: Path) -> Counter[str]:
    """Read workbook and count zero charging events per charger label."""
    workbook = load_workbook(filename=xlsx_path, data_only=True)
    sheet = workbook.active

    counts: Counter[str] = Counter()

    # start from row 2 to skip a potential header row
    for row_idx in range(2, sheet.max_row + 1):
        value_d = sheet[f"D{row_idx}"].value
        value_e = sheet[f"E{row_idx}"].value
        value_g = sheet[f"G{row_idx}"].value

        if str(value_e).strip() != "Charging transaction":
            continue

        if not is_zero(value_d):
            continue

        label = str(value_g).strip() if value_g is not None else "<missing charger label>"
        if not label:
            label = "<missing charger label>"

        counts[label] += 1

    return counts


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Count occurrences where column D is zero and column E is "
            "'Charging transaction', grouped by charger label in column G."
        )
    )
    parser.add_argument("xlsx_file", type=Path, help="Path to the input .xlsx file")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    xlsx_path = args.xlsx_file

    if not xlsx_path.exists():
        print(f"Error: file not found: {xlsx_path}", file=sys.stderr)
        return 1

    if xlsx_path.suffix.lower() != ".xlsx":
        print("Error: input must be an .xlsx file", file=sys.stderr)
        return 1

    try:
        counts = count_zero_charging_occurrences(xlsx_path)
    except Exception as exc:
        print(f"Error reading workbook: {exc}", file=sys.stderr)
        return 1

    if not counts:
        print("No zero charging occurrences found.")
        return 0

    for charger_label, occurrences in sorted(counts.items(), key=lambda item: item[0]):
        print(f"{charger_label} confronted zero charging {occurrences} times")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
