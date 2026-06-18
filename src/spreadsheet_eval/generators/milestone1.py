"""Backward-compatible Milestone 1 generator import.

The implementation moved to :mod:`spreadsheet_eval.generators.task_factory`
once the two-task prototype became the full 10-task benchmark factory.
"""

from pathlib import Path

from spreadsheet_eval.generators.task_factory import generate_task
from spreadsheet_eval.specs.task_schema import TaskConfig


def generate_milestone1_task(config: TaskConfig, task_dir: Path) -> str:
    """Compatibility wrapper for scripts or tests that still use the old name."""
    return generate_task(config, task_dir)
