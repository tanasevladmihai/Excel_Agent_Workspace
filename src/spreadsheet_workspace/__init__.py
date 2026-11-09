"""Local Excel and CSV tools for coding agents."""

from .config import Workspace
from .ingest import import_file
from .inspect import profile_path
from .publish import recover_catalog, verify_catalog, verify_output, write_table
from .tables import (
    aggregate,
    append_tables,
    deduplicate,
    derive_column,
    join_tables,
    read_table,
    rename_columns,
    select_rows,
    validate_table,
)
from .workbooks import edit_workbook

__all__ = [
    "Workspace",
    "aggregate",
    "append_tables",
    "deduplicate",
    "derive_column",
    "edit_workbook",
    "import_file",
    "join_tables",
    "profile_path",
    "read_table",
    "recover_catalog",
    "rename_columns",
    "select_rows",
    "validate_table",
    "verify_catalog",
    "verify_output",
    "write_table",
]
