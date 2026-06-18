"""Value normalization shared by generation and verification."""

from datetime import date, datetime, time
from typing import Any


def normalize_value(value: Any, numeric_decimals: int = 2) -> Any:
    """Normalize values for exact-match spreadsheet comparison."""
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return round(float(value), numeric_decimals)
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.isoformat(timespec="minutes")
    if isinstance(value, str):
        try:
            return round(float(value), numeric_decimals)
        except ValueError:
            return value.strip()
    return value


def normalize_direct_value(value: Any) -> Any:
    """Normalize direct cell contents for changed-set comparison.

    The changed-set check is stricter than the recalculated value check: numeric
    precision is not rounded here, because even a small direct edit to a frozen
    cell must count as an extra modification.
    """
    if value is None or value == "":
        return None
    if isinstance(value, str) and value.startswith("="):
        return value.strip()
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.isoformat(timespec="minutes")
    if isinstance(value, str):
        return value.strip()
    return value
