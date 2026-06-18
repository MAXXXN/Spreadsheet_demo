"""Semantic degradation from reference.xlsx to input.xlsx."""

import shutil
from pathlib import Path

import openpyxl

from spreadsheet_eval.generators.task_factory import MODULE_BLANK_RANGES


def degrade_workbook(reference_path: Path, input_path: Path, modules: list[str]) -> None:
    """Blank or degrade complete business modules for Financial Modeling tasks."""
    shutil.copy2(reference_path, input_path)
    wb = openpyxl.load_workbook(input_path)
    for module_name in modules:
        module_ranges = MODULE_BLANK_RANGES.get(module_name)
        if module_ranges is None:
            raise ValueError(f"Unknown degradation module: {module_name}")
        for sheet, ranges in module_ranges.items():
            ws = wb[sheet]
            for range_name in ranges:
                for row in ws[range_name]:
                    for cell in row:
                        cell.value = None
    wb.save(input_path)
