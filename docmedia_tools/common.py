"""Shared helpers for the Doc & Media Toolbox."""
from __future__ import annotations

import os
from pathlib import Path


def ensure_output_path(output_path: str, allowed_suffixes: set[str]) -> Path:
    if not output_path or not isinstance(output_path, str):
        raise ValueError("output_path must be a non-empty string")
    path = Path(output_path).expanduser()
    if path.suffix.lower() not in allowed_suffixes:
        raise ValueError(
            f"output_path must end with one of {sorted(allowed_suffixes)}, got {path.suffix!r}"
        )
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def file_result(path: Path) -> dict:
    return {
        "output_path": str(path.resolve()),
        "size_bytes": os.path.getsize(path),
    }
