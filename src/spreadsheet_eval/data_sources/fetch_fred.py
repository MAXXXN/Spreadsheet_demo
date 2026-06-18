"""FRED fixture fetcher.

This is an optional refresh path. Dataset generation should consume frozen CSV
fixtures rather than calling FRED live.
"""

from pathlib import Path


def fetch_fred_fixtures(output_dir: Path) -> None:
    """Prepare the optional FRED raw-fixture directory.

    Live FRED downloads are intentionally not part of default dataset
    generation. This helper creates the deterministic fixture location and a
    note explaining where frozen inputs should be placed when refreshing data.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    (output_dir / "README.md").write_text(
        "Place frozen FRED source files here when refreshing fixtures. "
        "Dataset generation must not depend on live FRED access.\n",
        encoding="utf-8",
    )
