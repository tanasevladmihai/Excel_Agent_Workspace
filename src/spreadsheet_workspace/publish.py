"""Validate staged files, publish versioned results, and reconcile metadata."""

from __future__ import annotations

import json
import os
import shutil
import uuid
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook

from .catalog import connect, find_output, list_outputs, register_output
from .config import Workspace
from .ingest import sha256_file
from .inspect import profile_path
from .models import OutputRecord, SpreadsheetError
from .tables import validate_table


def _safe_name(name: str) -> str:
    clean = "".join(c if c.isalnum() or c in "-_" else "_" for c in name).strip("_")
    return clean[:80] or "result"


def _escape_formula_text(frame: pd.DataFrame) -> pd.DataFrame:
    result = frame.copy()
    for column in result.select_dtypes(include=["object", "string"]).columns:
        result[column] = result[column].map(
            lambda value: (
                "'" + value
                if isinstance(value, str) and value.lstrip().startswith(("=", "+", "-", "@"))
                else value
            )
        )
    return result


def _target(ws: Workspace, name: str, suffix: str, destination: Path | None) -> Path:
    if destination:
        return destination.resolve()
    stamp = datetime.now(UTC).strftime("%Y%m%dT%H%M%SZ")
    return ws.folder("outputs") / f"{_safe_name(name)}_{stamp}_{uuid.uuid4().hex[:8]}.{suffix}"


def _publish(
    staged: Path,
    *,
    ws: Workspace,
    name: str,
    fmt: str,
    operation: str,
    input_ids: list[str],
    parameters: dict[str, Any],
    validation: dict[str, Any],
    destination: Path | None,
    replace: bool,
) -> OutputRecord:
    target = _target(ws, name, fmt, destination)
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists():
        if replace:
            backup = ws.folder("backups") / f"{target.stem}_{uuid.uuid4().hex[:8]}{target.suffix}"
            shutil.copy2(target, backup)
            validation["backup_path"] = str(backup)
        else:
            target = target.with_name(f"{target.stem}_{uuid.uuid4().hex[:8]}{target.suffix}")
    if staged.parent.resolve() != target.parent.resolve():
        local_stage = target.parent / f".{target.name}.{uuid.uuid4().hex}.tmp"
        shutil.copyfile(staged, local_stage)
        staged.unlink()
        staged = local_stage
    digest = sha256_file(staged)
    os.replace(staged, target)
    now = datetime.now(UTC).isoformat()
    sidecar = target.with_suffix(target.suffix + ".json")
    manifest = {
        "id": uuid.uuid4().hex,
        "path": str(target),
        "sha256": digest,
        "created_at": now,
        "format": fmt,
        "operation": operation,
        "input_ids": input_ids,
        "parameters": parameters,
        "validation": validation,
        "sidecar_path": str(sidecar),
    }
    sidecar_stage = sidecar.with_suffix(sidecar.suffix + ".tmp")
    sidecar_stage.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2, default=str), encoding="utf-8"
    )
    os.replace(sidecar_stage, sidecar)
    register_output(ws, manifest)
    return OutputRecord(manifest["id"], target, digest, now, fmt, operation, validation)


def write_table(
    frame: pd.DataFrame,
    *,
    name: str,
    fmt: str = "xlsx",
    ws: Workspace | None = None,
    input_ids: list[str] | None = None,
    parameters: dict[str, Any] | None = None,
    destination: str | Path | None = None,
    replace: bool = False,
    sheet: str = "Date",
    expected_totals: dict[str, float] | None = None,
    unique_keys: list[str] | None = None,
) -> OutputRecord:
    ws = ws or Workspace.at()
    ws.ensure_dirs()
    if fmt not in ("csv", "xlsx"):
        raise SpreadsheetError(f"Unsupported output format: {fmt}")
    expected = validate_table(frame, unique_keys=unique_keys)
    escaped = _escape_formula_text(frame)
    staged = ws.folder("tmp") / f"{uuid.uuid4().hex}.{fmt}"
    try:
        if fmt == "csv":
            escaped.to_csv(staged, index=False, encoding="utf-8-sig")
            actual = pd.read_csv(staged, encoding="utf-8-sig")
        else:
            escaped.to_excel(staged, index=False, sheet_name=sheet, engine="openpyxl")
            actual = pd.read_excel(staged, engine="openpyxl")
        if len(actual) != expected["row_count"] or list(actual.columns) != expected["columns"]:
            raise SpreadsheetError("Output validation failed: rows or columns changed")
        if fmt == "xlsx":
            workbook = load_workbook(staged, read_only=True)
            try:
                if workbook.sheetnames != [sheet]:
                    raise SpreadsheetError("Output validation failed: sheet name changed")
            finally:
                workbook.close()
        totals = {}
        for column, target_sum in (expected_totals or {}).items():
            if column not in actual:
                raise SpreadsheetError(f"Output total column missing: {column}")
            actual_sum = float(pd.to_numeric(actual[column], errors="raise").sum())
            if abs(actual_sum - target_sum) > 1e-8 * max(1.0, abs(target_sum)):
                raise SpreadsheetError(
                    f"Output total mismatch for {column}: {actual_sum} != {target_sum}"
                )
            totals[column] = actual_sum
        validation = {**expected, "formula_text_escaped": True, "reopened": True}
        validation["totals"] = totals
        return _publish(
            staged,
            ws=ws,
            name=name,
            fmt=fmt,
            operation="write_table",
            input_ids=input_ids or [],
            parameters=parameters or {},
            validation=validation,
            destination=Path(destination) if destination else None,
            replace=replace,
        )
    finally:
        staged.unlink(missing_ok=True)


def publish_workbook(
    staged: Path,
    *,
    ws: Workspace,
    name: str,
    input_ids: list[str],
    parameters: dict[str, Any],
    expected_sheets: list[str],
    destination: Path | None = None,
    replace: bool = False,
) -> OutputRecord:
    workbook = load_workbook(staged, read_only=False, data_only=False)
    actual_sheets = workbook.sheetnames
    workbook.close()
    if actual_sheets != expected_sheets:
        raise SpreadsheetError("Workbook validation failed: sheet names changed")
    return _publish(
        staged,
        ws=ws,
        name=name,
        fmt="xlsx",
        operation="edit_workbook",
        input_ids=input_ids,
        parameters=parameters,
        validation={"status": "passed", "sheets": actual_sheets, "reopened": True},
        destination=destination,
        replace=replace,
    )


def verify_output(value: str | Path, *, ws: Workspace | None = None) -> dict[str, Any]:
    ws = ws or Workspace.at()
    record = find_output(ws, value)
    if not record:
        raise SpreadsheetError(f"Output not registered: {value}")
    path = Path(record["path"])
    sidecar = Path(record["sidecar_path"])
    problems = []
    if not path.is_file():
        problems.append("output missing")
    elif sha256_file(path) != record["sha256"]:
        problems.append("output hash mismatch")
    if not sidecar.is_file():
        problems.append("sidecar missing")
    else:
        try:
            manifest = json.loads(sidecar.read_text(encoding="utf-8"))
            if manifest["id"] != record["id"] or manifest["sha256"] != record["sha256"]:
                problems.append("sidecar metadata mismatch")
        except (ValueError, KeyError, OSError):
            problems.append("sidecar unreadable")
    if path.is_file() and not problems:
        try:
            if record["format"] == "csv":
                actual = pd.read_csv(path, encoding="utf-8-sig")
                validation = json.loads(record["validation_json"])
                if "row_count" in validation and len(actual) != validation["row_count"]:
                    problems.append("row count mismatch")
            elif record["format"] == "xlsx":
                workbook = load_workbook(path, read_only=True)
                workbook.close()
        except Exception:
            problems.append("output cannot be reopened")
    return {"id": record["id"], "path": str(path), "ok": not problems, "problems": problems}


def verify_catalog(*, ws: Workspace | None = None) -> dict[str, Any]:
    ws = ws or Workspace.at()
    outputs = [verify_output(row["id"], ws=ws) for row in list_outputs(ws)]
    registered = {Path(row["path"]).resolve() for row in list_outputs(ws)}
    orphans = [
        str(path)
        for path in ws.folder("outputs").glob("*.*")
        if path.suffix in (".csv", ".xlsx") and path.resolve() not in registered
    ]
    with connect(ws) as db:
        sources = [
            {
                "id": row["id"],
                "ok": (ws.root / row["path"]).is_file()
                and sha256_file(ws.root / row["path"]) == row["sha256"],
            }
            for row in db.execute("SELECT id, path, sha256 FROM sources")
        ]
    return {
        "ok": all(x["ok"] for x in [*outputs, *sources]) and not orphans,
        "sources": sources,
        "outputs": outputs,
        "orphans": orphans,
    }


def recover_catalog(*, ws: Workspace | None = None) -> dict[str, int]:
    """Re-register intact source and output files from sidecars."""
    ws = ws or Workspace.at()
    recovered = 0
    sources = 0
    for sidecar in ws.folder("sources").glob("*/source.json"):
        try:
            manifest = json.loads(sidecar.read_text(encoding="utf-8"))
            path = ws.root / manifest["path"]
            if not path.is_file() or sha256_file(path) != manifest["sha256"]:
                continue
            profiles = profile_path(
                path, ws=ws, encoding=manifest["encoding"], delimiter=manifest["delimiter"]
            )
            with connect(ws) as db:
                db.execute(
                    "INSERT OR IGNORE INTO sources VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    tuple(
                        manifest[key]
                        for key in (
                            "id",
                            "path",
                            "original_name",
                            "sha256",
                            "size",
                            "imported_at",
                            "format",
                            "encoding",
                            "delimiter",
                        )
                    ),
                )
                db.execute(
                    "INSERT OR IGNORE INTO origins VALUES (?, ?, ?)",
                    (manifest["id"], manifest["original_path"], manifest["imported_at"]),
                )
                for profile in profiles:
                    db.execute(
                        "INSERT OR IGNORE INTO sheets VALUES (?, ?, ?, ?, ?)",
                        (
                            manifest["id"],
                            profile.sheet,
                            json.dumps(profile.columns, ensure_ascii=False),
                            profile.row_count,
                            json.dumps(profile.warnings, ensure_ascii=False),
                        ),
                    )
            sources += 1
        except (KeyError, ValueError, OSError, SpreadsheetError):
            continue
    for sidecar in ws.folder("outputs").glob("*.json"):
        try:
            manifest = json.loads(sidecar.read_text(encoding="utf-8"))
            if (
                Path(manifest["path"]).is_file()
                and sha256_file(Path(manifest["path"])) == manifest["sha256"]
            ):
                register_output(ws, manifest)
                recovered += 1
        except (KeyError, ValueError, OSError):
            continue
    return {"sources_seen": sources, "outputs_seen": recovered}
