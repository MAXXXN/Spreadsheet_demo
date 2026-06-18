"""Strict changed-set verification."""

from pathlib import Path

from spreadsheet_eval.workbook.cell_diff import CellDiff, diff_workbooks


def compute_changed_set(input_path: Path, output_path: Path) -> set[CellDiff]:
    """Compute the direct changed-cell set between two workbooks."""
    return set(diff_workbooks(input_path, output_path))
