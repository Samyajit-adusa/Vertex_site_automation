"""Settings loaded from config.json. Every business constant lives there, not in code."""
from __future__ import annotations

import copy
import json
from dataclasses import dataclass, field
from pathlib import Path

from ..paths import application_root

PROJECT_ROOT = application_root()
DEFAULT_CONFIG = PROJECT_ROOT / "config" / "generator.json"


@dataclass
class Settings:
    raw: dict
    root: Path = field(default=PROJECT_ROOT)

    # --- convenience accessors -------------------------------------------
    def _path(self, key: str) -> Path:
        p = Path(self.raw[key])
        return p if p.is_absolute() else self.root / p

    @property
    def master_dir(self) -> Path:
        return self._path("master_dir")

    @property
    def output_dir(self) -> Path:
        return self._path("output_dir")

    @property
    def log_dir(self) -> Path:
        return self._path("log_dir")

    def section(self, name: str) -> dict:
        return self.raw[name]

    def override(self, **sections) -> "Settings":
        """Copy with some values replaced, e.g. override(document_date={"allow_future": True})."""
        raw = copy.deepcopy(self.raw)
        for key, value in sections.items():
            if isinstance(value, dict) and isinstance(raw.get(key), dict):
                raw[key].update(value)
            else:
                raw[key] = value
        return Settings(raw=raw, root=self.root)


def load_settings(path: str | Path | None = None, root: Path | None = None) -> Settings:
    path = Path(path) if path else DEFAULT_CONFIG
    with open(path, encoding="utf-8") as fh:
        raw = json.load(fh)
    return Settings(raw=raw, root=root or path.resolve().parent)
