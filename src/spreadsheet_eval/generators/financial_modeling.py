"""Financial Modeling task generation."""

from pathlib import Path

from spreadsheet_eval.generators.task_factory import generate_task
from spreadsheet_eval.harbor.emit_tasks import emit_task, render_harbor_files
from spreadsheet_eval.specs.task_schema import TaskConfig


def generate_financial_modeling_task(config: TaskConfig, output_dir: Path) -> None:
    """Generate a Financial Modeling Harbor task."""
    if config.category != "Financial Modeling":
        raise ValueError(f"Expected Financial Modeling config, got {config.category}")
    task_dir = emit_task(config, output_dir)
    instruction = generate_task(config, task_dir)
    render_harbor_files(config, task_dir, instruction)
