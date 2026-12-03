"""Workspace paths and non-secret settings."""

from __future__ import annotations

import tomllib
from dataclasses import dataclass
from pathlib import Path
from typing import Any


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

    def _read_config(self) -> dict[str, Any]:
        path = self.root / "config" / "workspace.toml"
        if not path.exists():
            return {}
        with path.open("rb") as stream:
            return tomllib.load(stream)

    def limit(self, key: str, default: int) -> int:
        value = self._read_config().get("limits", {}).get(key, default)
        return int(value)

    def security_setting(self, key: str, default: Any) -> Any:
        """Return a security setting from config/workspace.toml or a default."""
        return self._read_config().get("security", {}).get(key, default)

    def ensure_dirs(self) -> None:
        for name in ("inbox", "sources", "outputs", "backups", "tmp"):
            self.folder(name).mkdir(parents=True, exist_ok=True)
