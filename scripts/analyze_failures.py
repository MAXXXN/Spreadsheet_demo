#!/usr/bin/env python3
"""Summarize Harbor jobs and write score/failure reports."""

from __future__ import annotations

import argparse
import csv
import json
from pathlib import Path
from typing import Any


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser()
    parser.add_argument("--runs-dir", type=Path, default=Path("jobs"))
    parser.add_argument(
        "--job",
        dest="job_dirs",
        action="append",
        type=Path,
        default=[],
        help="Specific Harbor job directory to summarize. Can be repeated.",
    )
    parser.add_argument("--output-dir", type=Path, default=Path("results"))
    return parser.parse_args()


def _read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def _job_dirs(runs_dir: Path) -> list[Path]:
    if (runs_dir / "result.json").exists():
        return [runs_dir]
    return sorted(path for path in runs_dir.iterdir() if (path / "result.json").exists())


def _eval_summary(job_result: dict[str, Any]) -> tuple[str, str, int, int, float]:
    evals = job_result.get("stats", {}).get("evals", {})
    if not evals:
        return "<unknown>", "<unknown>", 0, 0, 0.0
    eval_name, payload = next(iter(evals.items()))
    if "__" in eval_name:
        agent, dataset = eval_name.split("__", 1)
    else:
        agent, dataset = eval_name, "<unknown>"
    metrics = payload.get("metrics") or [{}]
    mean = float(metrics[0].get("mean", 0.0))
    return (
        agent,
        dataset,
        int(payload.get("n_trials", 0)),
        int(payload.get("n_errors", 0)),
        mean,
    )


def _manifest_category(task_id: str) -> str:
    path = Path("SpreadsheetEval") / task_id / "tests" / "manifest.json"
    if not path.exists():
        return ""
    return str(_read_json(path).get("category", ""))


def _trial_rows(job_dir: Path, agent: str) -> list[dict[str, Any]]:
    rows = []
    for trial_dir in sorted(path for path in job_dir.iterdir() if path.is_dir()):
        result_path = trial_dir / "result.json"
        if not result_path.exists():
            continue
        result = _read_json(result_path)
        verifier_result = result.get("verifier_result") or {}
        reward = verifier_result.get("rewards", {}).get("reward")
        exception = result.get("exception_info")
        exception_text = ""
        if isinstance(exception, dict):
            exception_type = exception.get("exception_type", "")
            exception_message = exception.get("exception_message", "")
            exception_text = ": ".join(part for part in [exception_type, exception_message] if part)
        elif exception is not None:
            exception_text = str(exception)
        stdout_path = trial_dir / "verifier" / "test-stdout.txt"
        message = stdout_path.read_text(encoding="utf-8").strip() if stdout_path.exists() else ""
        task_id = result.get("task_name", trial_dir.name.split("__", 1)[0])
        rows.append(
            {
                "job_dir": str(job_dir),
                "agent": agent,
                "task_id": task_id,
                "category": _manifest_category(task_id),
                "reward": reward,
                "exception": exception_text,
                "message": message,
            }
        )
    return rows


def _write_csv(path: Path, rows: list[dict[str, Any]], fieldnames: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        for row in rows:
            writer.writerow({field: row.get(field, "") for field in fieldnames})


def _compact_message(message: str, limit: int = 220) -> str:
    compact = " ".join(str(message).split())
    if len(compact) > limit:
        compact = compact[: limit - 3].rstrip() + "..."
    return compact.replace("|", "\\|")


def _failure_kind(row: dict[str, Any]) -> str:
    if row.get("exception"):
        return "Harbor exception"
    message = str(row.get("message", ""))
    if "Changed-set mismatch" in message:
        return "changed-set mismatch"
    if "Value mismatch" in message:
        return "value mismatch"
    if "Metamorphic" in message:
        return "metamorphic mismatch"
    if "Missing required files" in message:
        return "missing output"
    return "other verifier failure"


def _write_failure_report(path: Path, score_rows: list[dict[str, Any]], task_rows: list[dict[str, Any]]) -> None:
    lines = [
        "# Failure Analysis",
        "",
        "This report is generated from local Harbor job artifacts.",
        "",
        "## Job Summary",
        "",
        "| Job | Agent | Trials | Exceptions | Mean |",
        "| --- | --- | ---: | ---: | ---: |",
    ]
    for row in score_rows:
        lines.append(
            f"| `{row['job_dir']}` | `{row['agent']}` | {row['n_trials']} | "
            f"{row['n_errors']} | {float(row['mean']):.3f} |"
        )

    baseline_agents = {"oracle", "noop", "nop"}
    model_rows = [row for row in score_rows if row["agent"] not in baseline_agents]
    if model_rows:
        strongest = max(model_rows, key=lambda row: float(row["mean"]))
        target = "satisfied" if float(strongest["mean"]) <= 0.2 else "not satisfied"
        lines.extend(
            [
                "",
                "## Difficulty Target",
                "",
                (
                    f"The strongest completed non-oracle run is `{strongest['agent']}` on "
                    f"`{strongest['dataset']}` with mean `{float(strongest['mean']):.3f}`. "
                    f"The `<= 0.2` target is **{target}**."
                ),
            ]
        )

    lines.extend(["", "## Failure Pattern Summary", ""])
    issue_rows = [
        row
        for row in task_rows
        if row.get("exception")
        or (row.get("agent") not in baseline_agents and float(row.get("reward") or 0.0) < 1.0)
    ]
    if not issue_rows:
        lines.append("No unexpected task failures or Harbor exceptions were found in these jobs.")
    else:
        counts: dict[str, int] = {}
        for row in issue_rows:
            kind = _failure_kind(row)
            counts[kind] = counts.get(kind, 0) + 1
        lines.extend(["| Pattern | Count |", "| --- | ---: |"])
        for kind, count in sorted(counts.items()):
            lines.append(f"| {kind} | {count} |")

        lines.extend(["", "## Non-Oracle Failures Or Errors", ""])
        lines.extend(["| Agent | Task | Reward | Message |", "| --- | --- | ---: | --- |"])
        for row in issue_rows:
            message = _compact_message(str(row.get("message", "")))
            lines.append(
                f"| `{row['agent']}` | `{row['task_id']}` | {float(row.get('reward') or 0.0):.1f} | "
                f"{message} |"
            )

    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> int:
    args = parse_args()
    if args.job_dirs:
        job_dirs = args.job_dirs
    elif not args.runs_dir.exists():
        print(f"Runs directory does not exist yet: {args.runs_dir}")
        return 0
    else:
        job_dirs = _job_dirs(args.runs_dir)
    score_rows: list[dict[str, Any]] = []
    task_rows: list[dict[str, Any]] = []
    for job_dir in job_dirs:
        if not (job_dir / "result.json").exists():
            print(f"Skipping missing job result: {job_dir}")
            continue
        job_result = _read_json(job_dir / "result.json")
        agent, dataset, n_trials, n_errors, mean = _eval_summary(job_result)
        score_rows.append(
            {
                "job_dir": str(job_dir),
                "agent": agent,
                "dataset": dataset,
                "n_trials": n_trials,
                "n_errors": n_errors,
                "mean": mean,
                "started_at": job_result.get("started_at", ""),
                "finished_at": job_result.get("finished_at", ""),
            }
        )
        task_rows.extend(_trial_rows(job_dir, agent))

    args.output_dir.mkdir(parents=True, exist_ok=True)
    _write_csv(
        args.output_dir / "model_scores.csv",
        score_rows,
        ["job_dir", "agent", "dataset", "n_trials", "n_errors", "mean", "started_at", "finished_at"],
    )
    _write_csv(
        args.output_dir / "per_task_rewards.csv",
        task_rows,
        ["job_dir", "agent", "task_id", "category", "reward", "exception", "message"],
    )
    _write_failure_report(args.output_dir / "failure_analysis.md", score_rows, task_rows)
    print(f"Wrote {args.output_dir / 'model_scores.csv'}")
    print(f"Wrote {args.output_dir / 'per_task_rewards.csv'}")
    print(f"Wrote {args.output_dir / 'failure_analysis.md'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
