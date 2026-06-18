"""Dataset summary helpers."""

import json
from pathlib import Path


def summarize_dataset(dataset_dir: Path = Path("SpreadsheetEval")) -> dict[str, int]:
    """Return high-level dataset summary metrics."""
    task_dirs = sorted(path for path in dataset_dir.iterdir() if path.is_dir())
    summary = {
        "tasks": len(task_dirs),
        "financial_modeling": 0,
        "debugging": 0,
        "total_direct_edits": 0,
        "total_metamorphic_tests": 0,
    }
    for task_dir in task_dirs:
        manifest_path = task_dir / "tests" / "manifest.json"
        if not manifest_path.exists():
            continue
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        if manifest.get("category") == "Financial Modeling":
            summary["financial_modeling"] += 1
        if manifest.get("category") == "Debugging":
            summary["debugging"] += 1
        summary["total_direct_edits"] += len(manifest.get("edit_check_cells", []))
        summary["total_metamorphic_tests"] += len(manifest.get("metamorphic_tests", []))
    if summary["tasks"]:
        summary["average_direct_edits"] = round(summary["total_direct_edits"] / summary["tasks"])
    else:
        summary["average_direct_edits"] = 0
    return summary
