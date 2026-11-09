"""SQLite catalog. Spreadsheet contents remain in files."""

from __future__ import annotations

import json
import sqlite3
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
from typing import Any

from .config import Workspace

SCHEMA_VERSION = 1


@contextmanager
def connect(ws: Workspace) -> Iterator[sqlite3.Connection]:
    ws.ensure_dirs()
    db = sqlite3.connect(ws.db, timeout=30)
    db.row_factory = sqlite3.Row
    db.execute("PRAGMA journal_mode=WAL")
    db.execute("PRAGMA foreign_keys=ON")
    db.executescript(
        """
        CREATE TABLE IF NOT EXISTS sources (
          id TEXT PRIMARY KEY, path TEXT NOT NULL UNIQUE, original_name TEXT NOT NULL,
          sha256 TEXT NOT NULL UNIQUE, size INTEGER NOT NULL, imported_at TEXT NOT NULL,
          format TEXT NOT NULL, encoding TEXT, delimiter TEXT
        );
        CREATE TABLE IF NOT EXISTS origins (
          source_id TEXT NOT NULL REFERENCES sources(id), original_path TEXT NOT NULL,
          imported_at TEXT NOT NULL, UNIQUE(source_id, original_path)
        );
        CREATE TABLE IF NOT EXISTS sheets (
          source_id TEXT NOT NULL REFERENCES sources(id), name TEXT NOT NULL,
          columns_json TEXT NOT NULL, row_count INTEGER NOT NULL,
          warnings_json TEXT NOT NULL, PRIMARY KEY(source_id, name)
        );
        CREATE TABLE IF NOT EXISTS outputs (
          id TEXT PRIMARY KEY, path TEXT NOT NULL UNIQUE, sha256 TEXT NOT NULL,
          created_at TEXT NOT NULL, format TEXT NOT NULL, operation TEXT NOT NULL,
          input_ids_json TEXT NOT NULL, parameters_json TEXT NOT NULL,
          validation_json TEXT NOT NULL, sidecar_path TEXT NOT NULL
        );
        """
    )
    version = db.execute("PRAGMA user_version").fetchone()[0]
    if version not in (0, SCHEMA_VERSION):
        db.close()
        raise RuntimeError(f"Unsupported catalog schema version: {version}")
    db.execute(f"PRAGMA user_version={SCHEMA_VERSION}")
    db.commit()
    try:
        yield db
        db.commit()
    except Exception:
        db.rollback()
        raise
    finally:
        db.close()


def find_source(ws: Workspace, value: str) -> dict[str, Any] | None:
    with connect(ws) as db:
        row = db.execute("SELECT * FROM sources WHERE id=?", (value,)).fetchone()
        return dict(row) if row else None


def list_sources(ws: Workspace, query: str = "") -> list[dict[str, Any]]:
    with connect(ws) as db:
        rows = db.execute(
            """SELECT DISTINCT s.* FROM sources s LEFT JOIN sheets t ON s.id=t.source_id
               WHERE ?='' OR s.original_name LIKE ? OR t.name LIKE ? OR t.columns_json LIKE ?
               ORDER BY s.imported_at DESC""",
            (query, *(f"%{query}%",) * 3),
        ).fetchall()
        return [dict(row) for row in rows]


def list_outputs(ws: Workspace) -> list[dict[str, Any]]:
    with connect(ws) as db:
        return [dict(row) for row in db.execute("SELECT * FROM outputs ORDER BY created_at DESC")]


def find_output(ws: Workspace, value: str | Path) -> dict[str, Any] | None:
    with connect(ws) as db:
        row = db.execute(
            "SELECT * FROM outputs WHERE id=? OR path=?", (str(value), str(value))
        ).fetchone()
        return dict(row) if row else None


def register_output(ws: Workspace, manifest: dict[str, Any]) -> None:
    with connect(ws) as db:
        db.execute(
            """INSERT OR IGNORE INTO outputs VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                manifest["id"],
                manifest["path"],
                manifest["sha256"],
                manifest["created_at"],
                manifest["format"],
                manifest["operation"],
                json.dumps(manifest["input_ids"], ensure_ascii=False),
                json.dumps(manifest["parameters"], ensure_ascii=False),
                json.dumps(manifest["validation"], ensure_ascii=False),
                manifest["sidecar_path"],
            ),
        )
