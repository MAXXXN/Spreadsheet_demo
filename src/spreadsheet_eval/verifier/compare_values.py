"""Value-based workbook comparison."""

from typing import Any

from spreadsheet_eval.workbook.normalize import normalize_value


def values_equal(left: Any, right: Any, numeric_decimals: int = 2) -> bool:
    """Compare normalized values."""
    return normalize_value(left, numeric_decimals) == normalize_value(right, numeric_decimals)

