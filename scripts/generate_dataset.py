#!/usr/bin/env python3
"""Generate SpreadsheetEval Harbor task directories."""

import argparse
from pathlib import Path
from typing import Any

import yaml

from spreadsheet_eval.generators.task_factory import generate_task
from spreadsheet_eval.harbor.emit_tasks import emit_task, render_harbor_files
from spreadsheet_eval.specs.task_schema import TaskConfig

SMOKE_TASK_IDS = {
    "fm_001_three_statement_dcf",
    "dbg_001_three_statement_audit",
}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser()
    parser.add_argument("--config", type=Path, default=Path("configs/dataset.yaml"))
    parser.add_argument(
        "--scaffold-only",
        action="store_true",
        help="Create task directories without generating workbooks.",
    )
    parser.add_argument(
        "--smoke-only",
        action="store_true",
        help="Only create full generated artifacts for the two smoke-test tasks.",
    )
    return parser.parse_args()


def load_yaml(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as handle:
        return yaml.safe_load(handle)


def main() -> int:
    args = parse_args()
    dataset_config = load_yaml(args.config)
    output_dir = Path(dataset_config["output_dir"])
    output_dir.mkdir(parents=True, exist_ok=True)

    created = []
    generated = []
    scaffolded = []
    for task_config_path in dataset_config["tasks"]:
        config = TaskConfig.from_mapping(load_yaml(Path(task_config_path)))
        if args.smoke_only and config.task_id not in SMOKE_TASK_IDS:
            continue
        task_dir = emit_task(config, output_dir)
        created.append(task_dir)
        if not args.scaffold_only:
            instruction = generate_task(config, task_dir)
            render_harbor_files(config, task_dir, instruction)
            generated.append(config.task_id)
        else:
            scaffolded.append(config.task_id)

    print(f"Loaded {len(created)} task configs.")
    print(f"Created task directories under {output_dir}.")
    if generated:
        print("Generated full task artifacts:")
        for task_id in generated:
            print(f"  {task_id}")
    if scaffolded:
        print("Scaffold-only tasks:")
        for task_id in scaffolded:
            print(f"  {task_id}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
