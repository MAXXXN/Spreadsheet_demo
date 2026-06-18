"""README table rendering helpers."""

import json
from pathlib import Path


def render_task_matrix(dataset_dir: Path = Path("SpreadsheetEval")) -> str:
    """Render the benchmark task matrix for README insertion."""
    lines = [
        "| Task | Category | Template | Direct edits | Metamorphic tests |",
        "| --- | --- | --- | ---: | ---: |",
    ]
    for task_dir in sorted(path for path in dataset_dir.iterdir() if path.is_dir()):
        manifest_path = task_dir / "tests" / "manifest.json"
        if not manifest_path.exists():
            continue
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        lines.append(
            f"| `{manifest['task_id']}` | {manifest['category']} | "
            f"`{manifest['template']}` | {len(manifest.get('edit_check_cells', []))} | "
            f"{len(manifest.get('metamorphic_tests', []))} |"
        )
    return "\n".join(lines)
