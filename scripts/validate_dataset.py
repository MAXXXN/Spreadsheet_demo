#!/usr/bin/env python3
"""Validate generated SpreadsheetEval task structure."""

import argparse
from pathlib import Path

REQUIRED_FILES = [
    "instruction.md",
    "task.toml",
    "environment/Dockerfile",
    "environment/input.xlsx",
    "solution/reference.xlsx",
    "solution/solve.sh",
    "tests/reference.xlsx",
    "tests/manifest.json",
    "tests/verify_workbook.py",
    "tests/test.sh",
]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser()
    parser.add_argument("dataset_dir", type=Path)
    parser.add_argument("--allow-empty", action="store_true")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if not args.dataset_dir.is_dir():
        print(f"Missing dataset directory: {args.dataset_dir}")
        return 1

    if (args.dataset_dir / "task.toml").exists() or (args.dataset_dir / "instruction.md").exists():
        task_dirs = [args.dataset_dir]
    else:
        task_dirs = sorted(path for path in args.dataset_dir.iterdir() if path.is_dir())
    if not task_dirs:
        if args.allow_empty:
            print("Dataset directory exists but has no generated tasks yet.")
            return 0
        print("Dataset directory has no task directories.")
        return 1

    missing = []
    for task_dir in task_dirs:
        for relative in REQUIRED_FILES:
            path = task_dir / relative
            if not path.exists():
                missing.append(path)

    if missing:
        if args.allow_empty:
            print(f"Dataset scaffold has {len(task_dirs)} task directories.")
            print("Full task files are not generated yet.")
            return 0
        print("Missing required task files:")
        for path in missing:
            print(f"  {path}")
        return 1

    print(f"Validated {len(task_dirs)} task directories.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
