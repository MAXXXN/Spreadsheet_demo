"""Verifier manifest schema."""

from dataclasses import asdict, dataclass, field
from typing import Any, Literal

PatchOperation = Literal["set", "add", "multiply"]


@dataclass(frozen=True)
class CellRef:
    sheet: str
    cell: str


@dataclass(frozen=True)
class RangeRef:
    sheet: str
    range: str


@dataclass(frozen=True)
class CellPatch:
    sheet: str
    cell: str
    operation: PatchOperation
    value: float | int | str


@dataclass(frozen=True)
class MetamorphicTest:
    name: str
    patches: list[CellPatch]
    check_ranges: list[RangeRef]


@dataclass(frozen=True)
class Manifest:
    """All information needed by the verifier."""

    task_id: str
    category: str
    seed: int
    template: str
    files: dict[str, str]
    edit_check_cells: list[CellRef]
    frozen_ranges: list[RangeRef]
    value_check_ranges: list[RangeRef]
    metamorphic_tests: list[MetamorphicTest] = field(default_factory=list)
    normalization: dict[str, Any] = field(
        default_factory=lambda: {
            "numeric_decimals": 2,
            "date_format": "iso_date",
            "blank_equivalence": ["", None],
        }
    )

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

