"""Local Excel and CSV tools for coding agents."""

from .audit import audit_output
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
from .security import resolve_input_path, resolve_output_path, resolve_work_path
from .tables import (
    aggregate,
    append_tables,
    deduplicate,
    derive_column,
    join_tables,
    query_table,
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
    "audit_output",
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
    "query_table",
    "read_table",
    "recover_catalog",
    "rename_columns",
    "resolve_input_path",
    "resolve_output_path",
    "resolve_work_path",
    "search_catalog",
    "select_rows",
    "validate_table",
    "verify_catalog",
    "verify_output",
    "write_report",
    "write_table",
]
