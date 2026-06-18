"""Cell-level workbook diff utilities."""

from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

from spreadsheet_eval.workbook.normalize import normalize_direct_value


@dataclass(frozen=True)
class CellDiff:
    sheet: str
    cell: str


def _direct_value(value: Any) -> Any:
    return normalize_direct_value(value)


def diff_workbooks(input_path: Path, reference_path: Path) -> list[CellDiff]:
    """Return cells that differ directly between input and reference workbooks."""
    left = openpyxl.load_workbook(input_path, data_only=False)
    right = openpyxl.load_workbook(reference_path, data_only=False)
    diffs: list[CellDiff] = []

    sheet_names = sorted(set(left.sheetnames) | set(right.sheetnames))
    for sheet_name in sheet_names:
        if sheet_name not in left.sheetnames or sheet_name not in right.sheetnames:
            diffs.append(CellDiff(sheet_name, "__SHEET_STRUCTURE__"))
            continue

        ws_left = left[sheet_name]
        ws_right = right[sheet_name]
        max_row = max(ws_left.max_row, ws_right.max_row)
        max_col = max(ws_left.max_column, ws_right.max_column)
        for row in range(1, max_row + 1):
            for col in range(1, max_col + 1):
                left_value = _direct_value(ws_left.cell(row=row, column=col).value)
                right_value = _direct_value(ws_right.cell(row=row, column=col).value)
                if left_value != right_value:
                    diffs.append(CellDiff(sheet_name, f"{get_column_letter(col)}{row}"))

    return diffs
