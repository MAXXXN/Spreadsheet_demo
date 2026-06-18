"""Named-range helpers."""


def normalize_name(name: str) -> str:
    """Normalize a business label into an Excel-friendly named range."""
    return "_".join(name.strip().replace("-", " ").split())

