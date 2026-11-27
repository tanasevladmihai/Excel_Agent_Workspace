"""Public records and domain errors."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


class SpreadsheetError(Exception):
    """A user-actionable spreadsheet operation error."""


class UnsupportedWorkbook(SpreadsheetError):
    """The workbook cannot be safely rewritten by this project."""


@dataclass(frozen=True)
class SourceRecord:
    id: str
    path: Path
    original_name: str
    sha256: str
    size: int
    imported_at: str
    format: str
    encoding: str | None = None
    delimiter: str | None = None


@dataclass(frozen=True)
class OutputRecord:
    id: str
    path: Path
    sha256: str
    created_at: str
    format: str
    operation: str
    validation: dict[str, Any]


@dataclass(frozen=True)
class ColumnProfile:
    name: str
    inferred_type: str
    non_null_count: int
    null_count: int
    distinct_count: int
    is_unique: bool
    has_leading_zeros: bool
    sample_values: list[str]
    min_value: str | None = None
    max_value: str | None = None


@dataclass(frozen=True)
class TableProfile:
    source: str
    sheet: str
    columns: list[str]
    row_count: int
    preview: list[list[Any]]
    warnings: list[str]
    column_profiles: list[ColumnProfile] = field(default_factory=list)
