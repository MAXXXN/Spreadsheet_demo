"""Emit Harbor-native task directories."""

import shutil
import stat
from pathlib import Path

from jinja2 import Environment, FileSystemLoader, select_autoescape

from spreadsheet_eval.specs.task_schema import TaskConfig

TEMPLATE_DIR = Path(__file__).resolve().parent / "templates"
VERIFIER_SOURCE = Path(__file__).resolve().parents[1] / "verifier" / "verify_task.py"


def emit_task(config: TaskConfig, output_dir: Path) -> Path:
    """Create a Harbor task directory for config."""
    task_dir = output_dir / config.task_id
    task_dir.mkdir(parents=True, exist_ok=True)
    for child in ["environment", "solution", "tests"]:
        child_dir = task_dir / child
        child_dir.mkdir(parents=True, exist_ok=True)
        (child_dir / ".gitkeep").touch()
    return task_dir


def render_harbor_files(config: TaskConfig, task_dir: Path, instruction: str) -> None:
    """Render static Harbor files for a generated task."""
    env = Environment(
        loader=FileSystemLoader(str(TEMPLATE_DIR)),
        autoescape=select_autoescape(default=False),
        keep_trailing_newline=True,
    )
    context = {
        "instruction": instruction.strip(),
        "author_name": "SpreadsheetEval Builder",
        "author_email": "noreply@example.com",
        "category": config.category,
        "tag": "financial" if config.category == "Financial Modeling" else "debugging",
    }
    render_map = {
        "instruction.md.j2": task_dir / "instruction.md",
        "task.toml.j2": task_dir / "task.toml",
        "Dockerfile.j2": task_dir / "environment" / "Dockerfile",
        "solve.sh.j2": task_dir / "solution" / "solve.sh",
        "test.sh.j2": task_dir / "tests" / "test.sh",
    }
    for template_name, output_path in render_map.items():
        output_path.write_text(env.get_template(template_name).render(**context), encoding="utf-8")

    for script_path in [task_dir / "solution" / "solve.sh", task_dir / "tests" / "test.sh"]:
        mode = script_path.stat().st_mode
        script_path.chmod(mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)

    shutil.copy2(VERIFIER_SOURCE, task_dir / "tests" / "verify_workbook.py")
