"""Workspace path sandboxing and identifier validation helpers."""

from __future__ import annotations

from pathlib import Path

from .config import Workspace
from .models import SpreadsheetError


def _resolve_under(path: str | Path, roots: list[Path], label: str) -> Path:
    candidate = Path(path).resolve()
    for root in roots:
        if candidate.is_relative_to(root.resolve()):
            return candidate
    raise SpreadsheetError(f"Path outside allowed {label} boundary: {path}")


def resolve_input_path(path: str | Path, ws: Workspace) -> Path:
    """Resolve an input spreadsheet path within allowed read boundaries.

    Args:
        path: User- or agent-supplied path to a spreadsheet.
        ws: Active workspace instance.

    Returns:
        Resolved ``Path`` if permitted by workspace security settings.

    Raises:
        SpreadsheetError: If the path escapes allowed read roots.
    """
    candidate = Path(path).resolve()
    if bool(ws.security_setting("allow_external_reads", False)):
        return candidate
    raw_dirs = ws.security_setting("allowed_read_dirs", [])
    extra_roots = [Path(item).resolve() for item in raw_dirs] if isinstance(raw_dirs, list) else []
    allowed_roots = [ws.root.resolve(), *extra_roots]
    return _resolve_under(candidate, allowed_roots, "input")


def resolve_output_path(path: str | Path, ws: Workspace) -> Path:
    """Resolve an output destination path inside ``data/outputs`` or ``work/``."""
    allowed_roots = [ws.folder("outputs").resolve(), (ws.root / "work").resolve()]
    return _resolve_under(path, allowed_roots, "output")


def resolve_work_path(path: str | Path, ws: Workspace) -> Path:
    """Resolve a run artifact path strictly inside ``work/``."""
    return _resolve_under(path, [(ws.root / "work").resolve()], "work")


def validate_safe_segment(value: str, label: str = "identifier") -> str:
    """Validate that an identifier or URI segment has no traversal or separator chars."""
    if not value or not value.strip():
        raise SpreadsheetError(f"Empty {label}")
    if any(token in value for token in ("/", "\\", "..", "\x00")):
        raise SpreadsheetError(f"Invalid {label}: {value!r}")
    if any(ord(ch) < 32 for ch in value):
        raise SpreadsheetError(f"Invalid control character in {label}")
    return value
