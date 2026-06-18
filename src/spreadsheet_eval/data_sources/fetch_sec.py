"""SEC fixture fetcher.

The generator must not depend on live network access. This module is reserved
for optional fixture refreshes that write frozen files under fixtures/raw/sec/.
"""

from pathlib import Path


def fetch_sec_fixtures(output_dir: Path) -> None:
    """Prepare the optional SEC raw-fixture directory.

    Live SEC downloads are intentionally not part of default dataset
    generation. This helper creates the deterministic fixture location and a
    note explaining where frozen inputs should be placed when refreshing data.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    (output_dir / "README.md").write_text(
        "Place frozen SEC source files here when refreshing fixtures. "
        "Dataset generation must not depend on live SEC access.\n",
        encoding="utf-8",
    )
