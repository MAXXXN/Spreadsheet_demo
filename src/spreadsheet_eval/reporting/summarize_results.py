"""Model result summary helpers."""

import csv
from pathlib import Path


def summarize_results(model_scores_path: Path = Path("results/model_scores.csv")) -> dict[str, float]:
    """Return score summary metrics."""
    if not model_scores_path.exists():
        return {}
    rows = list(csv.DictReader(model_scores_path.open(encoding="utf-8")))
    return {
        row["agent"]: float(row["mean"])
        for row in rows
        if row.get("agent") and row.get("mean") not in {"", None}
    }
