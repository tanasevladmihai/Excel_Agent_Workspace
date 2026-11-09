"""Immutable source ingestion."""

from __future__ import annotations

import hashlib
import json
import shutil
import uuid
from datetime import UTC, datetime
from pathlib import Path

from .catalog import connect
from .config import Workspace
from .inspect import check_format, csv_settings, profile_path
from .models import SourceRecord


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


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
    profiles = profile_path(path, ws=ws, encoding=enc, delimiter=sep)
    digest = sha256_file(path)
    now = datetime.now(UTC).isoformat()
    with connect(ws) as db:
        existing = db.execute("SELECT * FROM sources WHERE sha256=?", (digest,)).fetchone()
        if existing:
            db.execute(
                "INSERT OR IGNORE INTO origins VALUES (?, ?, ?)",
                (existing["id"], str(path), now),
            )
            return SourceRecord(
                existing["id"],
                ws.root / existing["path"],
                existing["original_name"],
                existing["sha256"],
                existing["size"],
                existing["imported_at"],
                existing["format"],
                existing["encoding"],
                existing["delimiter"],
            )
        source_id = uuid.uuid4().hex
        destination = ws.folder("sources") / source_id / path.name
        destination.parent.mkdir(parents=True)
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
                "size": path.stat().st_size,
                "imported_at": now,
                "format": kind,
                "encoding": enc,
                "delimiter": sep,
            }
            (destination.parent / "source.json").write_text(
                json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            db.execute(
                "INSERT INTO sources VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (source_id, relative, path.name, digest, path.stat().st_size, now, kind, enc, sep),
            )
            db.execute("INSERT INTO origins VALUES (?, ?, ?)", (source_id, str(path), now))
            for profile in profiles:
                db.execute(
                    "INSERT INTO sheets VALUES (?, ?, ?, ?, ?)",
                    (
                        source_id,
                        profile.sheet,
                        json.dumps(profile.columns, ensure_ascii=False),
                        profile.row_count,
                        json.dumps(profile.warnings, ensure_ascii=False),
                    ),
                )
            db.commit()
        except Exception:
            destination.unlink(missing_ok=True)
            (destination.parent / "source.json").unlink(missing_ok=True)
            destination.parent.rmdir()
            raise
    return SourceRecord(
        source_id, destination, path.name, digest, path.stat().st_size, now, kind, enc, sep
    )
