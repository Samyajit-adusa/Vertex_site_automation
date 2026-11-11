"""Logging: console + daily file in logs/, one line per step, tagged [request_id] PCC <code>."""
from __future__ import annotations

import logging
from datetime import date

from .config import Settings


def setup_logging(settings: Settings, level: int = logging.INFO) -> None:
    root = logging.getLogger("bci")
    if root.handlers:
        return
    settings.log_dir.mkdir(parents=True, exist_ok=True)
    fmt = logging.Formatter("%(asctime)s %(levelname)-7s %(name)s %(message)s")
    for handler in (logging.StreamHandler(),
                    logging.FileHandler(settings.log_dir / f"bci_{date.today():%Y%m%d}.log", encoding="utf-8")):
        handler.setFormatter(fmt)
        root.addHandler(handler)
    root.setLevel(level)
