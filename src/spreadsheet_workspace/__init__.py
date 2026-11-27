"""Local Excel and CSV tools for coding agents."""

from .config import Workspace
from .ingest import import_file, import_files
from .inspect import profile_path
from .models import ColumnProfile
from .publish import recover_catalog, verify_catalog, verify_output, write_table
from .reports import write_report
from .search import (
    SearchHit,
    batch_intake,
    get_source_summary,
    init_run_workspace,
    search_catalog,
)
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
    "ColumnProfile",
    "SearchHit",
    "Workspace",
    "aggregate",
    "append_tables",
    "batch_intake",
    "deduplicate",
    "derive_column",
    "edit_workbook",
    "get_source_summary",
    "import_file",
    "import_files",
    "init_run_workspace",
    "join_tables",
    "profile_path",
    "read_table",
    "recover_catalog",
    "rename_columns",
    "search_catalog",
    "select_rows",
    "validate_table",
    "verify_catalog",
    "verify_output",
    "write_report",
    "write_table",
]
