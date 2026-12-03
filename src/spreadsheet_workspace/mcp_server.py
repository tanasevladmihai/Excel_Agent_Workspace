"""Local stdio MCP server (``sheets-mcp``) for Excel_Agent_Workspace."""

from __future__ import annotations

import argparse
import asyncio
import json
import logging
import os
import sys
import uuid
from collections.abc import Callable
from dataclasses import asdict
from pathlib import Path
from typing import Any, TypeVar

from mcp.server.mcpserver import MCPServer
from mcp.server.mcpserver.exceptions import ResourceError, ResourceNotFoundError, ToolError

from .audit import audit_output
from .catalog import ensure_schema, find_output, find_source
from .catalog import list_outputs as catalog_list_outputs
from .catalog import list_sources as catalog_list_sources
from .config import Workspace
from .mcp_schemas import CellChangeSpec, ErrorPayload, FilterSpec
from .models import SpreadsheetError, UnsupportedWorkbook
from .publish import recover_catalog as core_recover_catalog
from .search import (
    batch_intake as core_batch_intake,
)
from .search import (
    get_source_summary as core_get_source_summary,
)
from .search import (
    init_run_workspace as core_init_run_workspace,
)
from .search import (
    search_catalog as core_search_catalog,
)
from .search import (
    search_hits_as_dicts,
)
from .security import (
    resolve_input_path,
    resolve_output_path,
    resolve_work_path,
    validate_safe_segment,
)
from .tables import query_table as core_query_table
from .workbooks import edit_workbook as core_edit_workbook

_T = TypeVar("_T")
_LOGGER = logging.getLogger("spreadsheet_workspace.mcp")


def _configure_stderr_logging(level: int = logging.INFO) -> None:
    """Route all server diagnostics to stderr so stdout remains pure JSON-RPC."""
    logging.basicConfig(
        level=level,
        format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
        stream=sys.stderr,
        force=True,
    )


def _to_json(data: Any) -> str:
    return json.dumps(data, ensure_ascii=False, indent=2, default=str)


def _error_json(error_code: str, message: str) -> str:
    return ErrorPayload(error_code=error_code, message=message).model_dump_json()


def _write_json_atomic(target: Path, payload: dict[str, Any]) -> None:
    target.parent.mkdir(parents=True, exist_ok=True)
    staged = target.with_name(f".{target.name}.{uuid.uuid4().hex}.tmp")
    try:
        staged.write_text(_to_json(payload), encoding="utf-8")
        os.replace(staged, target)
    finally:
        staged.unlink(missing_ok=True)


def create_server(ws: Workspace | None = None, *, max_concurrency: int = 4) -> MCPServer:
    """Build and configure the ``spreadsheet-workspace`` MCP server instance.

    Args:
        ws: Workspace root (defaults to repository root).
        max_concurrency: Maximum concurrent blocking spreadsheet tasks.

    Returns:
        Configured ``MCPServer`` ready to run over stdio or in-memory test client.
    """
    workspace = ws or Workspace.at()
    ensure_schema(workspace)
    semaphore = asyncio.Semaphore(max(1, max_concurrency))

    server = MCPServer(
        name="spreadsheet-workspace",
        version="0.1.0",
        instructions=(
            "Local-first Excel and CSV workspace tools. "
            "Use batch_intake, search_catalog, and query_table for discovery; "
            "run complex pandas transforms via deterministic scripts in work/<run_id>/scripts/; "
            "and audit published outputs with verify_report."
        ),
    )

    async def _run_blocking(func: Callable[..., _T], *args: Any, **kwargs: Any) -> _T:
        async with semaphore:
            try:
                return await asyncio.to_thread(func, *args, **kwargs)
            except UnsupportedWorkbook as exc:
                _LOGGER.warning("Unsupported workbook: %s", exc)
                raise ToolError(_error_json("unsupported_workbook", str(exc))) from exc
            except SpreadsheetError as exc:
                _LOGGER.warning("Spreadsheet error: %s", exc)
                raise ToolError(_error_json("spreadsheet_error", str(exc))) from exc
            except ValueError as exc:
                _LOGGER.warning("Invalid input: %s", exc)
                raise ToolError(_error_json("invalid_input", str(exc))) from exc
            except OSError as exc:
                _LOGGER.error("I/O failure: %s", exc)
                raise ToolError(_error_json("io_error", str(exc))) from exc

    @server.tool(
        description=(
            "Import and deep-profile one or more CSV/XLSX files in parallel, "
            "indexing columns and samples into SQLite FTS5."
        )
    )
    async def batch_intake(
        paths: list[str],
        workers: int = 4,
        encoding: str | None = None,
        delimiter: str | None = None,
    ) -> str:
        def _exec() -> list[dict[str, Any]]:
            if not paths:
                raise SpreadsheetError("At least one input path is required")
            resolved = [resolve_input_path(item, workspace) for item in paths]
            clamped_workers = max(1, min(workers, 8))
            return core_batch_intake(
                resolved,
                ws=workspace,
                max_workers=clamped_workers,
                encoding=encoding,
                delimiter=delimiter,
            )

        return _to_json(await _run_blocking(_exec))

    @server.tool(description="List cataloged source spreadsheets matching an optional substring.")
    async def list_sources(query: str = "") -> str:
        rows = await _run_blocking(catalog_list_sources, workspace, query)
        return _to_json(rows)

    @server.tool(
        description="Get compact sheet metadata, column profiles, and candidate keys for a source."
    )
    async def get_source_summary(source_id: str) -> str:
        def _exec() -> dict[str, Any]:
            safe_id = validate_safe_segment(source_id, "source_id")
            return core_get_source_summary(safe_id, ws=workspace)

        return _to_json(await _run_blocking(_exec))

    @server.tool(
        description=(
            "Run hybrid SQLite FTS5 + metadata search across cataloged sheets, columns, "
            "and sample values (diacritic-insensitive)."
        )
    )
    async def search_catalog(
        query: str,
        source_id: str | None = None,
        sheet: str | None = None,
        data_type: str | None = None,
        top_k: int = 20,
    ) -> str:
        def _exec() -> list[dict[str, Any]]:
            clamped_top_k = max(1, min(top_k, 100))
            hits = core_search_catalog(
                query,
                ws=workspace,
                source_id=source_id,
                sheet=sheet,
                data_type=data_type,
                top_k=clamped_top_k,
            )
            return search_hits_as_dicts(hits)

        return _to_json(await _run_blocking(_exec))

    @server.tool(
        description=(
            "Query a source table with optional filters, column projection, "
            "and bounded row slicing (capped by limits.max_query_rows)."
        )
    )
    async def query_table(
        source_id: str,
        sheet: str | None = None,
        columns: list[str] | None = None,
        filters: list[FilterSpec] | None = None,
        text_columns: list[str] | None = None,
        limit: int = 50,
        offset: int = 0,
    ) -> str:
        def _exec() -> dict[str, Any]:
            record = find_source(workspace, source_id)
            target: str | Path = (
                source_id if record is not None else resolve_input_path(source_id, workspace)
            )
            filter_dicts = [flt.model_dump() for flt in (filters or [])]
            return core_query_table(
                target,
                ws=workspace,
                sheet=sheet,
                columns=columns,
                filters=filter_dicts,
                text_columns=text_columns,
                limit=limit,
                offset=offset,
            )

        return _to_json(await _run_blocking(_exec))

    @server.tool(
        description="Create an isolated work/<run_id>/ folder with plan.json template."
    )
    async def init_run_workspace(name: str = "task") -> str:
        result = await _run_blocking(core_init_run_workspace, name, ws=workspace)
        return _to_json(result)

    @server.tool(
        description=(
            "Apply targeted cell edits, formatting, or sheet renames/additions to an ordinary "
            "XLSX workbook with preflight safety checks and atomic publishing."
        )
    )
    async def edit_workbook(
        source: str,
        changes: list[CellChangeSpec],
        name: str = "edited_workbook",
        create_sheets: list[str] | None = None,
        rename_sheets: dict[str, str] | None = None,
        destination: str | None = None,
        replace: bool = False,
    ) -> str:
        def _exec() -> dict[str, Any]:
            record = find_source(workspace, source)
            target_source: str | Path = (
                source if record is not None else resolve_input_path(source, workspace)
            )
            resolved_dest = (
                resolve_output_path(destination, workspace) if destination is not None else None
            )
            output = core_edit_workbook(
                target_source,
                changes=[chg.to_edit_dict() for chg in changes],
                name=name,
                ws=workspace,
                create_sheets=create_sheets,
                rename_sheets=rename_sheets,
                destination=resolved_dest,
                replace=replace,
            )
            return asdict(output)

        return _to_json(await _run_blocking(_exec))

    @server.tool(
        description=(
            "Run an independent read-only audit on a published output against catalog hashes "
            "and optional work/<run_id>/plan.json invariants."
        )
    )
    async def verify_report(
        output: str,
        plan_path: str | None = None,
        write_report_path: str | None = None,
    ) -> str:
        def _exec() -> dict[str, Any]:
            resolved_plan = resolve_work_path(plan_path, workspace) if plan_path else None
            resolved_report = (
                resolve_work_path(write_report_path, workspace) if write_report_path else None
            )
            report = audit_output(output, ws=workspace, plan_path=resolved_plan)
            if resolved_report is not None:
                _write_json_atomic(resolved_report, report)
            return report

        return _to_json(await _run_blocking(_exec))

    @server.tool(description="List all published outputs registered in the workspace catalog.")
    async def list_outputs() -> str:
        rows = await _run_blocking(catalog_list_outputs, workspace)
        return _to_json(rows)

    @server.tool(
        description="Re-register intact source and output files from their JSON sidecar manifests."
    )
    async def recover_catalog() -> str:
        result = await _run_blocking(core_recover_catalog, ws=workspace)
        return _to_json(result)

    @server.resource(
        "workspace://config",
        name="Workspace Config",
        description="Sanitized limits and security boundaries from config/workspace.toml.",
        mime_type="application/json",
    )
    async def resource_config() -> str:
        def _read() -> dict[str, Any]:
            return {
                "root": str(workspace.root),
                "limits": {
                    "max_input_mb": workspace.limit("max_input_mb", 200),
                    "preview_rows": workspace.limit("preview_rows", 10),
                    "max_query_rows": workspace.limit("max_query_rows", 100),
                },
                "security": {
                    "allow_external_reads": bool(
                        workspace.security_setting("allow_external_reads", False)
                    ),
                    "allowed_read_dirs": workspace.security_setting("allowed_read_dirs", []),
                },
            }

        return _to_json(await asyncio.to_thread(_read))

    @server.resource(
        "workspace://catalog/sources",
        name="Catalog Sources",
        description="JSON list of imported immutable spreadsheet sources.",
        mime_type="application/json",
    )
    async def resource_catalog_sources() -> str:
        rows = await asyncio.to_thread(catalog_list_sources, workspace, "")
        return _to_json(rows)

    @server.resource(
        "workspace://sources/{source_id}/summary",
        name="Source Summary",
        description="Sheet schemas, column profiles, and candidate keys for a source ID.",
        mime_type="application/json",
    )
    async def resource_source_summary(source_id: str) -> str:
        def _read() -> dict[str, Any]:
            safe_id = validate_safe_segment(source_id, "source_id")
            return core_get_source_summary(safe_id, ws=workspace)

        try:
            return _to_json(await asyncio.to_thread(_read))
        except SpreadsheetError as exc:
            raise ResourceError(str(exc)) from exc
        except ValueError as exc:
            raise ResourceNotFoundError(str(exc)) from exc

    @server.resource(
        "workspace://outputs/{output_id}",
        name="Output Manifest",
        description="Catalog metadata and provenance sidecar for a published output ID.",
        mime_type="application/json",
    )
    async def resource_output_manifest(output_id: str) -> str:
        def _read() -> dict[str, Any]:
            safe_id = validate_safe_segment(output_id, "output_id")
            record = find_output(workspace, safe_id)
            if record is None:
                raise ResourceNotFoundError(f"Output not found: {safe_id}")
            sidecar = Path(record["sidecar_path"])
            if sidecar.is_file():
                return dict(json.loads(sidecar.read_text(encoding="utf-8")))
            return record

        try:
            return _to_json(await asyncio.to_thread(_read))
        except ResourceNotFoundError:
            raise
        except (SpreadsheetError, OSError, ValueError) as exc:
            raise ResourceError(str(exc)) from exc

    @server.resource(
        "workspace://runs/{run_id}/plan",
        name="Run Plan",
        description="JSON execution plan stored at work/<run_id>/plan.json.",
        mime_type="application/json",
    )
    async def resource_run_plan(run_id: str) -> str:
        def _read() -> dict[str, Any]:
            safe_run = validate_safe_segment(run_id, "run_id")
            plan_file = resolve_work_path(
                workspace.root / "work" / safe_run / "plan.json", workspace
            )
            if not plan_file.is_file():
                raise ResourceNotFoundError(f"Plan not found for run: {safe_run}")
            return dict(json.loads(plan_file.read_text(encoding="utf-8")))

        try:
            return _to_json(await asyncio.to_thread(_read))
        except ResourceNotFoundError:
            raise
        except (SpreadsheetError, OSError, ValueError) as exc:
            raise ResourceError(str(exc)) from exc

    @server.prompt(
        name="centralize_workbooks",
        description="Guide multi-workbook centralization, filtering, and styled report creation.",
    )
    async def centralize_workbooks(goal: str, file_paths: str) -> str:
        return (
            "Follow the adaptive multi-agent spreadsheet pipeline using MCP tools:\n"
            f"Goal: {goal}\n"
            f"Input paths: {file_paths}\n\n"
            "1. Call `init_run_workspace` to allocate an isolated `work/<run_id>/` directory.\n"
            "2. Call `batch_intake` with all input paths in a single call.\n"
            "3. Inspect `get_source_summary`, `search_catalog`, and bounded `query_table` "
            "calls to identify join keys, leading-zero `text_columns`, and filters.\n"
            "4. Write `work/<run_id>/plan.json` and execute multi-table pandas transforms + "
            "`write_report(...)` in `work/<run_id>/scripts/run.py`.\n"
            "5. Run `verify_report` with `--plan` invariants from a clean context before "
            "reporting the final output in Romanian."
        )

    @server.prompt(
        name="audit_report",
        description="Guide independent read-only verification of a published Excel report.",
    )
    async def audit_report(output_id: str, run_id: str) -> str:
        return (
            "Perform an independent read-only audit:\n"
            f"- Read `workspace://runs/{run_id}/plan` and `workspace://outputs/{output_id}`.\n"
            f"- Call `verify_report(output='{output_id}', "
            f"plan_path='work/{run_id}/plan.json', "
            f"write_report_path='work/{run_id}/verification.json')`.\n"
            "- Confirm row counts, key totals, unique keys, leading-zero preservation, and "
            "formula-text escaping before issuing PASS/FAIL."
        )

    return server


def main(argv: list[str] | None = None) -> int:
    """CLI entry point for running the local stdio MCP server."""
    parser = argparse.ArgumentParser(
        prog="sheets-mcp",
        description="Run the local stdio MCP server for Excel_Agent_Workspace.",
    )
    parser.add_argument("--root", type=Path, help="Workspace root override")
    parser.add_argument(
        "--max-concurrency",
        type=int,
        default=4,
        help="Max concurrent blocking spreadsheet operations",
    )
    parser.add_argument("--debug", action="store_true", help="Enable debug logging to stderr")
    args = parser.parse_args(argv)

    _configure_stderr_logging(logging.DEBUG if args.debug else logging.INFO)
    ws = Workspace.at(args.root)
    server = create_server(ws, max_concurrency=args.max_concurrency)
    server.run(transport="stdio")
    return 0


if __name__ == "__main__":
    sys.exit(main())
