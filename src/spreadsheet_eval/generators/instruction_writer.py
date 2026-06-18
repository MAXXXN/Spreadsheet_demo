"""Instruction generation for Harbor tasks."""

from spreadsheet_eval.specs.task_schema import TaskConfig


def build_instruction(config: TaskConfig) -> str:
    """Return agent-facing instruction text for a task."""
    return (
        "Complete the workbook according to the business rules in the file. "
        "Preserve the existing workbook structure and write the final answer to output.xlsx."
    )

