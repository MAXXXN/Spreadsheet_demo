"""Load frozen fixture files for deterministic generation."""

from pathlib import Path


def require_file(path: Path) -> Path:
    """Return path if it exists, otherwise raise a clear error."""
    if not path.is_file():
        raise FileNotFoundError(f"Missing fixture file: {path}")
    return path

