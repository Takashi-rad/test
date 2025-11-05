"""Combine multiple sheets from an Excel workbook into a single sheet.

This script reads every sheet in an Excel workbook, adds a column
indicating the original sheet name, and writes a combined sheet to a new
workbook. The new workbook defaults to ``<original_name>_combined.xlsx``
but can be overridden with the ``--output`` option.
"""
from __future__ import annotations

import argparse
import importlib
import importlib.util
from collections import defaultdict
from pathlib import Path
from types import ModuleType
from typing import Any, Dict, Iterable, List, Sequence

_OPENPYXL: ModuleType | None = None


def _ensure_openpyxl() -> ModuleType:
    """Load ``openpyxl`` on demand so ``--help`` works without it installed."""

    global _OPENPYXL
    if _OPENPYXL is None:
        spec = importlib.util.find_spec("openpyxl")
        if spec is None:
            raise SystemExit(
                "openpyxl is required to combine Excel workbooks. Install it via "
                "'pip install openpyxl'."
            )
        _OPENPYXL = importlib.import_module("openpyxl")
    return _OPENPYXL


def _normalise_headers(headers: Sequence[object]) -> List[str]:
    """Return column names mirroring pandas' handling of duplicates/empties."""

    counts: Dict[str, int] = defaultdict(int)
    normalised: List[str] = []
    for index, header in enumerate(headers):
        if header is None or (isinstance(header, str) and header.strip() == ""):
            base = f"Unnamed: {index}"
        else:
            base = str(header)

        count = counts[base]
        counts[base] += 1
        if count:
            normalised.append(f"{base}.{count}")
        else:
            normalised.append(base)
    return normalised


def _iter_rows(worksheet: Any) -> Iterable[Sequence[object]]:
    """Yield rows from a worksheet as tuples of cell values."""

    for row in worksheet.iter_rows(values_only=True):
        yield tuple(row)


def combine_sheets(source: Path, output: Path, combined_sheet_name: str) -> Path:
    """Combine every sheet from ``source`` into ``combined_sheet_name``.

    Parameters
    ----------
    source:
        Path to the Excel workbook to read.
    output:
        Path to the Excel workbook that will be written.
    combined_sheet_name:
        Name of the sheet that will contain the combined rows.

    Returns
    -------
    Path
        The path of the output workbook that was written.
    """
    openpyxl = _ensure_openpyxl()
    workbook = openpyxl.load_workbook(filename=source, data_only=True)

    if not workbook.sheetnames:
        raise ValueError(f"No sheets found in {source}")

    # Track the combined header order and row data.
    combined_columns: List[str] = ["Sheet"]
    column_index: Dict[str, int] = {"Sheet": 0}
    combined_rows: List[List[object]] = []

    for sheet_name in workbook.sheetnames:
        worksheet = workbook[sheet_name]
        rows = list(_iter_rows(worksheet))

        if not rows:
            continue

        headers = _normalise_headers(rows[0])

        # Register new columns that weren't seen before.
        for header in headers:
            if header not in column_index:
                column_index[header] = len(combined_columns)
                combined_columns.append(header)

        for raw_row in rows[1:]:
            # Skip trailing empty rows
            if all(cell is None for cell in raw_row):
                continue

            row_data: List[object] = [None] * len(combined_columns)
            row_data[column_index["Sheet"]] = sheet_name

            for position, value in enumerate(raw_row):
                if position >= len(headers):
                    break
                header = headers[position]
                index = column_index[header]
                row_data[index] = value

            combined_rows.append(row_data)

    output.parent.mkdir(parents=True, exist_ok=True)

    combined_workbook = openpyxl.Workbook()
    combined_sheet = combined_workbook.active
    combined_sheet.title = combined_sheet_name
    combined_sheet.append(combined_columns)

    for row in combined_rows:
        # Extend rows that were created before new columns were discovered.
        if len(row) < len(combined_columns):
            row.extend([None] * (len(combined_columns) - len(row)))
        combined_sheet.append(row)

    combined_workbook.save(output)
    return output


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Combine all sheets in an Excel workbook into a single sheet "
            "while keeping track of their source sheet name."
        )
    )
    parser.add_argument(
        "source",
        type=Path,
        help="Path to the source Excel workbook (.xlsx).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        help=(
            "Path for the combined workbook. Defaults to ``<source>_combined.xlsx`` "
            "in the same directory as the source file."
        ),
    )
    parser.add_argument(
        "--sheet-name",
        default="Combined",
        help="Name of the sheet that will hold the combined data.",
    )
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    source: Path = args.source
    if not source.is_file():
        parser.error(f"Source file '{source}' does not exist")

    output: Path
    if args.output is not None:
        output = args.output
    else:
        output = source.with_name(f"{source.stem}_combined{source.suffix}")

    result_path = combine_sheets(source, output, args.sheet_name)
    print(f"Combined workbook written to {result_path}")


if __name__ == "__main__":
    main()
