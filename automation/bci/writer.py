"""Output/file handling: naming, idempotency check, atomic write."""
from __future__ import annotations

import hashlib
import json
import os
import re
import tempfile
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from .config import Settings
from .errors import ExistingTemplateConflict, StorageError

CREATED, UNCHANGED, REPLACED = "CREATED", "UNCHANGED", "REPLACED"


def safe_part(text: str) -> str:
    return re.sub(r"_+", "_", re.sub(r"[^A-Za-z0-9]+", "_", text or "")).strip("_")


def output_path(settings: Settings, product_class_code: str, description: str, legacy: str,
                document_date: date, pattern_key: str = "file_name") -> Path:
    out = settings.section("output")
    values = {"product_class_code": safe_part(product_class_code), "description": safe_part(description),
              "legacy": safe_part(legacy), "document_date": document_date.isoformat()}
    name = re.sub(r"_+", "_", out[pattern_key].format(**values)).replace("_.", ".")
    folder = settings.output_dir / out.get("subfolder", "").format(**values)
    return folder / name


def _canonical(value):
    if isinstance(value, (pd.Timestamp, datetime)):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return "" if value is None or (isinstance(value, float) and pd.isna(value)) else str(value).strip()


def content_hash(rows: pd.DataFrame) -> str:
    payload = [list(rows.columns)] + [[_canonical(v) for v in r] for r in rows.itertuples(index=False)]
    return hashlib.sha256(json.dumps(payload).encode()).hexdigest()


def existing_hash(path: Path, sheet: str) -> str | None:
    """Hash of an existing file's content (read back, so manual edits are detected too)."""
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb[sheet]
        values = list(ws.iter_rows(values_only=True))
        wb.close()
    except Exception:
        return None                               # unreadable/corrupt -> treat as changed
    if not values:
        return None
    return content_hash(pd.DataFrame(values[1:], columns=values[0]))


def write_template(rows: pd.DataFrame, path: Path, settings: Settings) -> tuple[str, str]:
    """Write atomically. Returns (action, sha256)."""
    tpl = settings.section("template")
    policy = settings.section("output").get("on_existing", "replace_if_changed")
    new_hash = content_hash(rows)

    action = CREATED
    if path.exists():
        old_hash = existing_hash(path, tpl["sheet_name"])
        if old_hash == new_hash:
            return UNCHANGED, new_hash
        if policy == "error":
            raise ExistingTemplateConflict(
                f"{path.name} already exists for this Product Class Code and Document Date with different content")
        action = REPLACED

    wb = Workbook()
    ws = wb.active
    ws.title = tpl["sheet_name"]
    ws.append(list(rows.columns))
    for cell in ws[1]:
        cell.font = Font(bold=True)
    date_col = list(rows.columns).index("Document Date") + 1
    for record in rows.itertuples(index=False):
        ws.append([v.to_pydatetime() if isinstance(v, pd.Timestamp) else v for v in record])
    for r in range(2, ws.max_row + 1):
        ws.cell(r, date_col).number_format = tpl.get("excel_date_format", "mm-dd-yy")
    for i, name in enumerate(rows.columns, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = max(12, len(name) + 3)
    ws.freeze_panes = "A2"

    tmp_name = None
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=path.parent, suffix=".tmp", delete=False) as tmp:
            tmp_name = tmp.name
        wb.save(tmp_name)
        os.replace(tmp_name, path)                # atomic: readers see old or new file, never half
    except Exception as exc:
        if tmp_name and os.path.exists(tmp_name):
            os.remove(tmp_name)
        raise StorageError(f"Could not save {path.name}: {exc}") from exc
    return action, new_hash
