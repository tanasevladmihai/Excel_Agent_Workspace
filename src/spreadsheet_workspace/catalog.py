"""SQLite catalog with WAL concurrency safety and FTS5 metadata indexing."""

from __future__ import annotations

import json
import sqlite3
import time
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
from typing import Any

from .config import Workspace

SCHEMA_VERSION = 2
_LOCK_RETRY_DELAYS = (0.02, 0.05, 0.1, 0.25, 0.5)

_SCHEMA_SQL = """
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
CREATE TABLE IF NOT EXISTS column_profiles (
  source_id TEXT NOT NULL REFERENCES sources(id),
  sheet TEXT NOT NULL,
  column_name TEXT NOT NULL,
  inferred_type TEXT NOT NULL,
  non_null_count INTEGER NOT NULL,
  null_count INTEGER NOT NULL,
  distinct_count INTEGER NOT NULL,
  is_unique INTEGER NOT NULL,
  has_leading_zeros INTEGER NOT NULL,
  sample_values_json TEXT NOT NULL,
  min_value TEXT,
  max_value TEXT,
  PRIMARY KEY(source_id, sheet, column_name)
);
CREATE VIRTUAL TABLE IF NOT EXISTS catalog_fts USING fts5(
  source_id UNINDEXED,
  sheet,
  column_name,
  file_name,
  inferred_type,
  sample_text,
  tokenize='unicode61 remove_diacritics 2'
);
"""


def _open_raw(db_path: Path, *, isolation_level: str | None) -> sqlite3.Connection:
    db = sqlite3.connect(db_path, timeout=30.0, isolation_level=isolation_level)
    db.row_factory = sqlite3.Row
    db.execute("PRAGMA busy_timeout=30000")
    db.execute("PRAGMA foreign_keys=ON")
    return db


def ensure_schema(ws: Workspace) -> None:
    """Ensure the SQLite catalog exists and is migrated to SCHEMA_VERSION.

    Avoids acquiring a write lock on already-initialized databases so concurrent
    readers never block each other.
    """
    ws.ensure_dirs()
    if ws.db.is_file():
        probe = _open_raw(ws.db, isolation_level="DEFERRED")
        try:
            version = int(probe.execute("PRAGMA user_version").fetchone()[0])
            if version == SCHEMA_VERSION:
                return
            if version > SCHEMA_VERSION:
                raise RuntimeError(f"Unsupported catalog schema version: {version}")
        finally:
            probe.close()

    last_error: sqlite3.OperationalError | None = None
    for delay in (*_LOCK_RETRY_DELAYS, None):
        db = _open_raw(ws.db, isolation_level=None)
        try:
            db.execute("PRAGMA journal_mode=WAL")
            db.execute("PRAGMA synchronous=NORMAL")
            db.execute("BEGIN IMMEDIATE")
            version = int(db.execute("PRAGMA user_version").fetchone()[0])
            if version > SCHEMA_VERSION:
                db.execute("ROLLBACK")
                raise RuntimeError(f"Unsupported catalog schema version: {version}")
            if version < SCHEMA_VERSION:
                for statement in _SCHEMA_SQL.strip().split(";"):
                    stmt = statement.strip()
                    if stmt:
                        db.execute(stmt)
                db.execute(f"PRAGMA user_version={SCHEMA_VERSION}")
            db.execute("COMMIT")
            return
        except sqlite3.OperationalError as exc:
            try:
                if db.in_transaction:
                    db.execute("ROLLBACK")
            except sqlite3.Error:
                pass
            if "locked" in str(exc).lower() and delay is not None:
                last_error = exc
                time.sleep(delay)
                continue
            raise
        finally:
            db.close()
    if last_error is not None:
        raise last_error


@contextmanager
def connect(ws: Workspace, *, write: bool = True) -> Iterator[sqlite3.Connection]:
    """Open a WAL-safe connection to the workspace catalog.

    Pass ``write=False`` for read-only queries so no SQLite write lock is taken.
    """
    ensure_schema(ws)
    db = _open_raw(ws.db, isolation_level="IMMEDIATE" if write else "DEFERRED")
    try:
        yield db
        if write:
            db.commit()
    except Exception:
        if write:
            db.rollback()
        raise
    finally:
        db.close()


def find_source(ws: Workspace, value: str) -> dict[str, Any] | None:
    with connect(ws, write=False) as db:
        row = db.execute("SELECT * FROM sources WHERE id=?", (value,)).fetchone()
        return dict(row) if row else None


def list_sources(ws: Workspace, query: str = "") -> list[dict[str, Any]]:
    with connect(ws, write=False) as db:
        rows = db.execute(
            """SELECT DISTINCT s.* FROM sources s LEFT JOIN sheets t ON s.id=t.source_id
               WHERE ?='' OR s.original_name LIKE ? OR t.name LIKE ? OR t.columns_json LIKE ?
               ORDER BY s.imported_at DESC""",
            (query, *(f"%{query}%",) * 3),
        ).fetchall()
        return [dict(row) for row in rows]


def list_outputs(ws: Workspace) -> list[dict[str, Any]]:
    with connect(ws, write=False) as db:
        return [dict(row) for row in db.execute("SELECT * FROM outputs ORDER BY created_at DESC")]


def find_output(ws: Workspace, value: str | Path) -> dict[str, Any] | None:
    with connect(ws, write=False) as db:
        row = db.execute(
            "SELECT * FROM outputs WHERE id=? OR path=?", (str(value), str(value))
        ).fetchone()
        return dict(row) if row else None


def register_output(ws: Workspace, manifest: dict[str, Any]) -> None:
    with connect(ws, write=True) as db:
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
