"""Immutable, concurrency-safe source ingestion with parallel batch support."""

from __future__ import annotations

import hashlib
import json
import shutil
import sqlite3
import uuid
from collections.abc import Sequence
from concurrent.futures import ThreadPoolExecutor
from datetime import UTC, datetime
from pathlib import Path

from .catalog import connect
from .config import Workspace
from .inspect import check_format, csv_settings, profile_path
from .models import SourceRecord, TableProfile


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def _record_from_row(ws: Workspace, row: sqlite3.Row) -> SourceRecord:
    return SourceRecord(
        row["id"],
        ws.root / row["path"],
        row["original_name"],
        row["sha256"],
        row["size"],
        row["imported_at"],
        row["format"],
        row["encoding"],
        row["delimiter"],
    )


def _store_profiles(
    db: sqlite3.Connection,
    *,
    source_id: str,
    file_name: str,
    profiles: list[TableProfile],
) -> None:
    db.execute("DELETE FROM catalog_fts WHERE source_id=?", (source_id,))
    for profile in profiles:
        db.execute(
            "INSERT OR IGNORE INTO sheets VALUES (?, ?, ?, ?, ?)",
            (
                source_id,
                profile.sheet,
                json.dumps(profile.columns, ensure_ascii=False),
                profile.row_count,
                json.dumps(profile.warnings, ensure_ascii=False),
            ),
        )
        if profile.column_profiles:
            for col in profile.column_profiles:
                db.execute(
                    """INSERT OR REPLACE INTO column_profiles VALUES
                       (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (
                        source_id,
                        profile.sheet,
                        col.name,
                        col.inferred_type,
                        col.non_null_count,
                        col.null_count,
                        col.distinct_count,
                        int(col.is_unique),
                        int(col.has_leading_zeros),
                        json.dumps(col.sample_values, ensure_ascii=False),
                        col.min_value,
                        col.max_value,
                    ),
                )
                db.execute(
                    """INSERT INTO catalog_fts
                       (source_id, sheet, column_name, file_name, inferred_type, sample_text)
                       VALUES (?, ?, ?, ?, ?, ?)""",
                    (
                        source_id,
                        profile.sheet,
                        col.name,
                        file_name,
                        col.inferred_type,
                        " ".join(col.sample_values),
                    ),
                )
        else:
            for col_name in profile.columns:
                db.execute(
                    """INSERT INTO catalog_fts
                       (source_id, sheet, column_name, file_name, inferred_type, sample_text)
                       VALUES (?, ?, ?, ?, ?, ?)""",
                    (source_id, profile.sheet, col_name, file_name, "", ""),
                )


def import_file(
    path: str | Path,
    *,
    ws: Workspace | None = None,
    encoding: str | None = None,
    delimiter: str | None = None,
) -> SourceRecord:
    ws = ws or Workspace.at()
    ws.ensure_dirs()
    path = Path(path).resolve()
    kind = check_format(path, ws)
    enc, sep = csv_settings(path, encoding, delimiter) if kind == "csv" else (None, None)
    digest = sha256_file(path)
    now = datetime.now(UTC).isoformat()

    # Fast read-only deduplication check before profiling or copying.
    with connect(ws, write=False) as db:
        existing = db.execute("SELECT * FROM sources WHERE sha256=?", (digest,)).fetchone()
    if existing:
        with connect(ws, write=True) as db:
            db.execute(
                "INSERT OR IGNORE INTO origins VALUES (?, ?, ?)",
                (existing["id"], str(path), now),
            )
        return _record_from_row(ws, existing)

    # Compute deep profile and stage immutable copy outside the DB write lock.
    profiles = profile_path(path, ws=ws, encoding=enc, delimiter=sep, deep=True)
    source_id = uuid.uuid4().hex
    destination = ws.folder("sources") / source_id / path.name
    destination.parent.mkdir(parents=True)
    size = path.stat().st_size
    try:
        shutil.copyfile(path, destination)
        if sha256_file(destination) != digest:
            raise OSError("Source changed during import; retry")
        relative = str(destination.relative_to(ws.root))
        manifest = {
            "id": source_id,
            "path": relative,
            "original_name": path.name,
            "original_path": str(path),
            "sha256": digest,
            "size": size,
            "imported_at": now,
            "format": kind,
            "encoding": enc,
            "delimiter": sep,
        }
        (destination.parent / "source.json").write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        with connect(ws, write=True) as db:
            existing_now = db.execute("SELECT * FROM sources WHERE sha256=?", (digest,)).fetchone()
            if existing_now:
                db.execute(
                    "INSERT OR IGNORE INTO origins VALUES (?, ?, ?)",
                    (existing_now["id"], str(path), now),
                )
                shutil.rmtree(destination.parent, ignore_errors=True)
                return _record_from_row(ws, existing_now)
            db.execute(
                "INSERT INTO sources VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (source_id, relative, path.name, digest, size, now, kind, enc, sep),
            )
            db.execute("INSERT INTO origins VALUES (?, ?, ?)", (source_id, str(path), now))
            _store_profiles(db, source_id=source_id, file_name=path.name, profiles=profiles)
    except sqlite3.IntegrityError:
        shutil.rmtree(destination.parent, ignore_errors=True)
        with connect(ws, write=True) as db:
            winner = db.execute("SELECT * FROM sources WHERE sha256=?", (digest,)).fetchone()
            if winner is None:
                raise
            db.execute(
                "INSERT OR IGNORE INTO origins VALUES (?, ?, ?)",
                (winner["id"], str(path), now),
            )
            return _record_from_row(ws, winner)
    except Exception:
        shutil.rmtree(destination.parent, ignore_errors=True)
        raise

    return SourceRecord(source_id, destination, path.name, digest, size, now, kind, enc, sep)


def import_files(
    paths: Sequence[str | Path],
    *,
    ws: Workspace | None = None,
    max_workers: int = 4,
    encoding: str | None = None,
    delimiter: str | None = None,
) -> list[SourceRecord]:
    """Import multiple files concurrently while preserving input order."""
    ws = ws or Workspace.at()
    ws.ensure_dirs()
    if not paths:
        return []
    worker_count = max(1, min(max_workers, len(paths)))
    if worker_count == 1:
        return [
            import_file(p, ws=ws, encoding=encoding, delimiter=delimiter) for p in paths
        ]
    with ThreadPoolExecutor(max_workers=worker_count) as pool:
        futures = [
            pool.submit(import_file, p, ws=ws, encoding=encoding, delimiter=delimiter)
            for p in paths
        ]
        return [future.result() for future in futures]
