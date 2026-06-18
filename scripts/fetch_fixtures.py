#!/usr/bin/env python3
"""Optional fixture refresh entrypoint."""

from pathlib import Path

from spreadsheet_eval.data_sources.fetch_fred import fetch_fred_fixtures
from spreadsheet_eval.data_sources.fetch_sec import fetch_sec_fixtures


def main() -> int:
    fetch_sec_fixtures(Path("fixtures/raw/sec"))
    fetch_fred_fixtures(Path("fixtures/raw/fred"))
    Path("fixtures/normalized").mkdir(parents=True, exist_ok=True)
    print("Fixture directories are ready. Default generation uses frozen fixtures only.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
