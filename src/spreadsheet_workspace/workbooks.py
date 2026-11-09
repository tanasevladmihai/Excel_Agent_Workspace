"""Targeted XLSX editing with capability checks."""

from __future__ import annotations

import uuid
from copy import copy
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

from .catalog import find_source
from .config import Workspace
from .inspect import check_format, preflight_xlsx
from .models import OutputRecord, SpreadsheetError, UnsupportedWorkbook
from .publish import publish_workbook


def edit_workbook(
    source: str | Path,
    *,
    changes: list[dict[str, Any]],
    name: str = "edited_workbook",
    ws: Workspace | None = None,
    create_sheets: list[str] | None = None,
    rename_sheets: dict[str, str] | None = None,
    destination: str | Path | None = None,
    replace: bool = False,
) -> OutputRecord:
    ws = ws or Workspace.at()
    ws.ensure_dirs()
    record = find_source(ws, str(source))
    path = ws.root / record["path"] if record else Path(source).resolve()
    if check_format(path, ws) != "xlsx":
        raise UnsupportedWorkbook("Only ordinary XLSX files can be edited")
    unsafe = preflight_xlsx(path)
    if unsafe:
        raise UnsupportedWorkbook(
            f"Workbook contains features unsafe to rewrite: {', '.join(unsafe[:8])}"
        )
    workbook = load_workbook(path, data_only=False, keep_links=True)
    staged = ws.folder("tmp") / f"{uuid.uuid4().hex}.xlsx"
    try:
        for old, new in (rename_sheets or {}).items():
            if old not in workbook or new in workbook:
                raise SpreadsheetError(f"Cannot rename sheet {old} to {new}")
            workbook[old].title = new
        for title in create_sheets or []:
            if title in workbook:
                raise SpreadsheetError(f"Sheet already exists: {title}")
            workbook.create_sheet(title)
        for change in changes:
            title, address = change["sheet"], change["cell"]
            if title not in workbook:
                raise SpreadsheetError(f"Sheet not found: {title}")
            cell = workbook[title][address]
            if "value" in change:
                cell.value = change["value"]
            if "number_format" in change:
                cell.number_format = change["number_format"]
            if "bold" in change:
                old_font = copy(cell.font)
                cell.font = Font(
                    name=old_font.name,
                    size=old_font.sz,
                    bold=bool(change["bold"]),
                    italic=old_font.italic,
                    color=old_font.color,
                )
            if "fill" in change:
                cell.fill = PatternFill(fill_type="solid", fgColor=change["fill"])
        expected_sheets = workbook.sheetnames.copy()
        workbook.save(staged)
        workbook.close()
        reopened = load_workbook(staged, data_only=False)
        try:
            for change in changes:
                cell = reopened[change["sheet"]][change["cell"]]
                if "value" in change and cell.value != change["value"]:
                    raise SpreadsheetError(f"Edited cell failed validation: {change['cell']}")
                if "number_format" in change and cell.number_format != change["number_format"]:
                    raise SpreadsheetError(f"Edited format failed validation: {change['cell']}")
                if "bold" in change and bool(cell.font.bold) != bool(change["bold"]):
                    raise SpreadsheetError(f"Edited font failed validation: {change['cell']}")
        finally:
            reopened.close()
        return publish_workbook(
            staged,
            ws=ws,
            name=name,
            input_ids=[record["id"]] if record else [],
            parameters={
                "changes": changes,
                "create_sheets": create_sheets or [],
                "rename_sheets": rename_sheets or {},
            },
            expected_sheets=expected_sheets,
            destination=Path(destination) if destination else None,
            replace=replace,
        )
    finally:
        staged.unlink(missing_ok=True)
