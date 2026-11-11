"""Data retrieval: the approved BCI Template tab (base rows) + ATC Matrix (descriptions)
from the master workbooks.

Master workbooks sit in master_dir (one per legacy, e.g. ...BCI_Ahold.xlsx, ...BCI_Delhaize.xlsx).
The approved BCI Template tab holds the store/division combinations; every new Product Class
Code reuses exactly those rows.
The legacy is taken from the file name. Loading is cached per file modification time, so an
API process picks up a replaced master file without a restart.
"""
from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

from .config import Settings
from .errors import SchemaError, SourceDataError

log = logging.getLogger("bci.master")


# --------------------------------------------------------------------------- #
# Small helpers
# --------------------------------------------------------------------------- #
def is_blank(v) -> bool:
    return v is None or (isinstance(v, float) and pd.isna(v)) or (isinstance(v, str) and not v.strip()) \
        or v is pd.NaT


def norm(v) -> str:
    return "" if is_blank(v) else re.sub(r"\s+", " ", str(v)).strip().upper()


def norm_key(v) -> str:
    t = norm(v).replace(" ", "")
    try:
        return str(int(float(t)))
    except ValueError:
        return t


def read_sheet_with_header(xls: pd.ExcelFile, sheet: str, required: list[str], max_scan: int = 25) -> pd.DataFrame:
    """The header row is found by its labels, so extra title rows above it don't matter."""
    raw = pd.read_excel(xls, sheet_name=sheet, header=None, dtype=object)
    wanted = [norm(r) for r in required]
    for i in range(min(max_scan, len(raw))):
        labels = [norm(v) for v in raw.iloc[i].tolist()]
        if all(w in labels for w in wanted):
            headers = [f"_col{j}" if is_blank(v) else str(v).strip() for j, v in enumerate(raw.iloc[i])]
            df = raw.iloc[i + 1:].copy()
            df.columns = headers
            return df.dropna(how="all").reset_index(drop=True)
    raise SchemaError(f"Sheet '{sheet}': header row with columns {required} not found")


def find_col(df: pd.DataFrame, label: str, required: bool = True) -> str | None:
    for c in df.columns:
        if norm(c) == norm(label):
            return c
    if required:
        raise SchemaError(f"Column '{label}' not found. Available: {list(df.columns)}")
    return None


# --------------------------------------------------------------------------- #
# Data classes
# --------------------------------------------------------------------------- #
@dataclass
class MasterWorkbook:
    legacy: str
    path: Path
    base_rows: pd.DataFrame                  # approved BCI Template rows, template column order
    base_code: str                           # Product Class Code the approved tab was built for
    atc: dict[str, str]                      # product class code -> description (optional tab)


@dataclass
class MasterData:
    workbooks: list[MasterWorkbook] = field(default_factory=list)
    errors: dict[str, str] = field(default_factory=dict)       # legacy/file -> load error

    @property
    def atc_catalog(self) -> dict[str, str]:
        catalog: dict[str, str] = {}
        for wb in self.workbooks:
            for code, desc in wb.atc.items():
                catalog.setdefault(code, desc)
        return catalog


# --------------------------------------------------------------------------- #
# Loading
# --------------------------------------------------------------------------- #
def legacy_from_name(path: Path, legacies: list[str]) -> str | None:
    name = path.stem.upper()
    return next((l for l in legacies if l.upper() in name), None)


def load_workbook(path: Path, legacy: str, settings: Settings) -> MasterWorkbook:
    sheets = settings.section("sheets")
    tpl = settings.section("template")
    ac = settings.section("atc_columns")
    columns = tpl["columns"]

    try:
        xls = pd.ExcelFile(path)
    except Exception as exc:
        raise SourceDataError(f"Cannot open master file {path.name}: {exc}") from exc
    if sheets["base_template"] not in xls.sheet_names:
        raise SchemaError(f"{path.name}: sheet '{sheets['base_template']}' is missing")

    # Approved BCI Template tab. Formula columns (Division Code, Document Number) are read as
    # their saved values; the file must have been saved in Excel so those values exist.
    base = read_sheet_with_header(xls, sheets["base_template"], columns[:3])
    missing = [c for c in columns if find_col(base, c, required=False) is None]
    if missing:
        raise SchemaError(f"{path.name}: BCI Template is missing columns {missing}")
    base = base[[find_col(base, c) for c in columns]]
    base.columns = columns
    loc_col = tpl["derived_columns"]["location_code"]
    base = base[base[loc_col].map(lambda v: not is_blank(v))].reset_index(drop=True)
    if base.empty:
        raise SourceDataError(f"{path.name}: BCI Template tab has no rows")

    pcc_col = tpl["dynamic_columns"]["product_class_code"]
    base_codes = sorted({norm_key(v) for v in base[pcc_col] if not is_blank(v)})
    base_code = base_codes[0] if len(base_codes) == 1 else ""

    # ATC Matrix – optional, only used for the description in the file name
    atc: dict[str, str] = {}
    if sheets.get("atc_matrix") in xls.sheet_names:
        try:
            atc_df = read_sheet_with_header(xls, sheets["atc_matrix"], [ac["code"]])
            c_code = find_col(atc_df, ac["code"])
            c_desc = find_col(atc_df, ac["description"], required=False)
            for _, r in atc_df.iterrows():
                code = norm_key(r[c_code])
                if code:
                    desc = "" if c_desc is None or is_blank(r[c_desc]) else str(r[c_desc]).split("(")[0].strip()
                    atc.setdefault(code, re.sub(r"\s+", " ", desc))
        except SchemaError as exc:
            log.warning("%s: ATC Matrix ignored (%s)", path.name, exc)

    log.info("Loaded master %s (%s): %d BCI rows (base code %s), ATC codes %s",
             path.name, legacy, len(base), base_code or "-", sorted(atc))
    return MasterWorkbook(legacy=legacy, path=path, base_rows=base, base_code=base_code, atc=atc)


_CACHE: dict[Path, tuple[tuple, MasterWorkbook]] = {}


def load_masters(settings: Settings) -> MasterData:
    """Load every master workbook in master_dir. A broken file is recorded, not fatal."""
    data = MasterData()
    folder = settings.master_dir
    if not folder.exists():
        data.errors["master_dir"] = f"Master folder not found: {folder}"
        return data

    files = sorted(p for p in folder.glob("*.xls*") if not p.name.startswith("~$"))
    legacies = settings.raw.get("legacies", [])
    seen_legacy: set[str] = set()
    for path in files:
        legacy = legacy_from_name(path, legacies)
        if not legacy:
            data.errors[path.name] = f"Cannot tell legacy from file name (expected one of {legacies})"
            continue
        if legacy in seen_legacy:
            data.errors[path.name] = f"More than one master file for legacy {legacy}; file ignored"
            continue
        try:
            st = path.stat()
            mtime = (st.st_mtime_ns, st.st_size)          # reload when the file is replaced
            cached = _CACHE.get(path)
            wb = cached[1] if cached and cached[0] == mtime else load_workbook(path, legacy, settings)
            _CACHE[path] = (mtime, wb)
            data.workbooks.append(wb)
            seen_legacy.add(legacy)
        except Exception as exc:                      # schema change, unreadable file, ...
            log.error("Master %s could not be loaded: %s", path.name, exc)
            data.errors[legacy] = str(exc)
    if not files:
        data.errors["master_dir"] = f"No master workbooks found in {folder}"
    return data
