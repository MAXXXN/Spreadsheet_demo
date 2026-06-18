"""Task configuration schema."""

from dataclasses import dataclass, field
from typing import Any, Literal

TaskCategory = Literal["Financial Modeling", "Debugging"]


@dataclass(frozen=True)
class TaskDifficulty:
    """Difficulty knobs recorded in each task config."""

    sheet_count: int
    target_edit_cells: int | None = None
    root_errors: int | None = None
    metamorphic_tests: int = 0


@dataclass(frozen=True)
class TaskConfig:
    """Normalized task config loaded from configs/tasks/*.yaml."""

    task_id: str
    category: TaskCategory
    template: str
    seed: int
    difficulty: TaskDifficulty
    degradation: dict[str, Any] = field(default_factory=dict)
    error_injections: list[str] = field(default_factory=list)

    @classmethod
    def from_mapping(cls, data: dict[str, Any]) -> "TaskConfig":
        difficulty = TaskDifficulty(**data.get("difficulty", {}))
        return cls(
            task_id=data["task_id"],
            category=data["category"],
            template=data["template"],
            seed=int(data["seed"]),
            difficulty=difficulty,
            degradation=data.get("degradation", {}),
            error_injections=list(data.get("error_injections", [])),
        )

