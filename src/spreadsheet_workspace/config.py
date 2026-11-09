"""Workspace paths and non-secret settings."""

from __future__ import annotations

import tomllib
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class Workspace:
    root: Path

    @classmethod
    def at(cls, root: str | Path | None = None) -> Workspace:
        return cls(Path(root).resolve() if root else Path(__file__).resolve().parents[2])

    @property
    def data(self) -> Path:
        return self.root / "data"

    @property
    def db(self) -> Path:
        return self.data / "catalog.sqlite3"

    def folder(self, name: str) -> Path:
        return self.data / name

    def limit(self, key: str, default: int) -> int:
        path = self.root / "config" / "workspace.toml"
        if not path.exists():
            return default
        with path.open("rb") as stream:
            value = tomllib.load(stream).get("limits", {}).get(key, default)
        return int(value)

    def ensure_dirs(self) -> None:
        for name in ("inbox", "sources", "outputs", "backups", "tmp"):
            self.folder(name).mkdir(parents=True, exist_ok=True)
