"""Workbook construction schema."""

from dataclasses import dataclass, field


@dataclass(frozen=True)
class WorkbookSpec:
    """Business workbook specification used to build reference.xlsx."""

    task_id: str
    template: str
    seed: int
    sheets: list[str]
    historical_periods: int
    forecast_periods: int
    scenario_count: int = 3
    named_ranges: list[str] = field(default_factory=list)
    hidden_ranges: list[str] = field(default_factory=list)

