"""Business modes (Brick & Mortar, eCommerce): each has its own Vertex site, store-list tab, and folders."""
from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path

from .paths import application_root

MODES_CONFIG = application_root() / "config" / "modes.json"
REQUIRED_FIELDS = ("label", "vertex_url", "store_list_sheet", "master_dir", "artifact_dir", "references")


@dataclass(frozen=True)
class Mode:
    key: str
    label: str
    vertex_url: str
    store_list_sheet: str
    master_dir: Path
    artifact_dir: Path
    references: dict
    config_path: Path = MODES_CONFIG

    @property
    def generator_output_dir(self) -> Path:
        return self.artifact_dir / "generator_output"

    @property
    def generator_log_dir(self) -> Path:
        return self.artifact_dir / "generator_logs"

    @property
    def generated_dir(self) -> Path:
        return self.artifact_dir / "generated"

    @property
    def downloads_dir(self) -> Path:
        """Parent of the timestamped run folders; earlier runs are kept."""
        return self.artifact_dir / "downloads"


def load_modes(path: str | Path = None) -> tuple[str, dict[str, Mode]]:
    """Return (default mode key, modes by key) from config/modes.json."""
    path = Path(path or MODES_CONFIG)
    try:
        raw = json.loads(path.read_text(encoding="utf-8-sig"))
        base = path.resolve().parent

        def resolve(value):
            value = Path(value)
            return value if value.is_absolute() else (base / value).resolve()

        modes = {}
        for key, entry in raw["modes"].items():
            missing = [field for field in REQUIRED_FIELDS if not entry.get(field)]
            if missing:
                raise ValueError(f"mode '{key}' is missing {', '.join(missing)}")
            modes[key] = Mode(key=key, label=entry["label"], vertex_url=entry["vertex_url"],
                              store_list_sheet=entry["store_list_sheet"],
                              master_dir=resolve(entry["master_dir"]), artifact_dir=resolve(entry["artifact_dir"]),
                              references={legacy: resolve(ref) for legacy, ref in entry["references"].items()},
                              config_path=path)
        default = raw.get("default_mode") or next(iter(modes))
        if default not in modes:
            raise ValueError(f"default_mode '{default}' is not one of {', '.join(modes)}")
        return default, modes
    except (OSError, ValueError, KeyError, TypeError, AttributeError, StopIteration) as error:
        raise RuntimeError(f"Cannot load modes from {path}: {error}") from error


def get_mode(key: str | None = None, path: str | Path = None) -> Mode:
    """Mode by key or label (case-insensitive); the configured default if key is empty."""
    default, modes = load_modes(path)
    if not key:
        return modes[default]
    wanted = key.strip().lower()
    for mode in modes.values():
        if wanted in (mode.key.lower(), mode.label.lower()):
            return mode
    raise ValueError(f"Unknown mode '{key}'. Choose one of: {', '.join(f'{m.key} ({m.label})' for m in modes.values())}")
