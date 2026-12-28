"""
ATC Result Validation – run locally
===================================

FOLDER LAYOUT (created automatically on first run, next to this script)

    ATC_Validation/
        atc_validation.py
        input/     <- put the files here
        output/    <- validated files are written here

WHAT TO PUT IN input/

  1. The ATC reference workbook, e.g. ATC_100005_Other_Household_Products_BCI_Ahold.xlsx.
     Ahold layout   : Prism Store List (eCommerce) or B&M Store List (Brick & Mortar), Ahold Tax Rates,
                      ATC Matrix, Vlookup Table
     Delhaize layout: Prism Store List or B&M Store List, Tax Rates (LOC / STATE / T_RATE1..8 in %), ATC Matrix
     Several workbooks (e.g. Ahold + Delhaize) can sit in input/ together; each is processed
     with its own lookups.
  2. The result file(s) from the tax engine (.xlsx / .xls / .csv), with the same columns as the
     Results tab: documentNumber (col C), combinedRate (col I), and so on.
     If no separate result file is present, the Results tab inside the reference workbook is
     processed instead.

RUN
    python atc_validation.py

OUTPUT (in output/, one file per result file)

  <result file name>_Validated_<timestamp>.xlsx
    - the result sheet with the Results-tab columns filled in:
      X | Prism Store Number | Store # | State | Tax Plan | ADUSA Tax Rate | Tax Rate Validation
      plus a Match Status column that says why a row could not be validated
    - Summary        : counts of TRUE / FALSE / not validated
    - Reconciliation : only when the input already holds manual values (like the Results tab);
                       compares the script with the manual Tax Plan / ADUSA rate / validation

LOGIC (per row)
    documentNumber  'PDZ-100005' or '01294-100005' -> Location Code + ATC # '100005'
    Location Code   -> store list -> numeric code '02604' is Store # 2604; otherwise
                       Location Name 'Stop & Shop #600' -> Store # 600
    Store #         -> Ahold Tax Rates (Location) / Tax Rates (LOC) -> State
    State + ATC #   -> ATC Matrix -> Tax Plan (NH / VA / WV use the -AH / -DA column by legacy)
    Tax Plan        -> Ahold Tax Rates plan column for that store -> ADUSA Tax Rate (NT = 0)
                       Cells with several plans ('2,3') use MULTI_PLAN_RULE ("first" by default)
    Tax Rate Validation = combinedRate (col I) == ADUSA Tax Rate (col W), compared at full precision

Rates are written with the number format 0.0#### so 0.0635 displays as 0.0635, not 0.064.

Requires: Python 3.9+, pandas, openpyxl     (pip install pandas openpyxl)
"""

from __future__ import annotations

import logging
import re
import sys
import tempfile
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# =============================================================================
# SETTINGS – change here if your folders, tab names or headers differ
# =============================================================================
from .paths import application_root

BASE_DIR = application_root()
INPUT_DIR = BASE_DIR / "data" / "references"
OUTPUT_DIR = BASE_DIR / "artifacts" / "comparison_output"
logger = logging.getLogger("vertex.comparison")

# Reference tabs
PRISM_SHEET, PRISM_CODE, PRISM_NAME, PRISM_TAXPAYER, PRISM_STATE = (
    "Prism Store List", "Location Code", "Location Name", "Taxpayer Code", "Main Division")
BM_SHEET = "B&M Store List"
# The workflow passes the selected mode's tab (eCommerce: Prism, Brick & Mortar: B&M); the standalone
# script accepts either.
STORE_LIST_SHEETS = [PRISM_SHEET, BM_SHEET]
# Tax rates tab: Ahold files use "Ahold Tax Rates" (Location / State / 1..8, decimals),
# Delhaize files use "Tax Rates" (LOC / STATE / T_RATE1..T_RATE8, percentages). Both are supported.
RATES_SHEETS = ["Ahold Tax Rates", "Tax Rates"]          # first one found in the workbook is used
RATES_LOCATION = ["Location", "LOC"]                     # any of these header names
RATES_STATE = ["State"]
PLAN_COL_RE = re.compile(r"^(?:T_?RATE)?(\d+)$")        # '1', '2.0', 'T_RATE1' -> plan 1
CLOSED_MARKER = "CLOS"                                  # 'NC-clos' in the STATE column = closed store

ATC_SHEET, ATC_ID = "ATC Matrix", "ATC #"

# Optional tab (present in Ahold files). When missing, the built-in tables below are used.
LOOKUP_SHEET = "Vlookup Table"
LOOKUP_COMPANY, LOOKUP_LEGACY = "Company Code", "Legacy"
LOOKUP_STATE, LOOKUP_ABBR = "State", "Abbbreviation"          # spelled as in the workbook

# Company (Taxpayer) Code -> legacy, used for the -AH / -DA ATC Matrix columns.
# Vlookup Table values override these. Add new company codes here if they appear.
DEFAULT_COMPANY_LEGACY = {
    "2000": "AHOLD", "2020": "AHOLD", "2030": "AHOLD",
    "2010": "DELHAIZE", "2040": "DELHAIZE", "2041": "DELHAIZE", "2042": "DELHAIZE",
}
US_STATES = {
    "AL": "ALABAMA", "AK": "ALASKA", "AZ": "ARIZONA", "AR": "ARKANSAS", "CA": "CALIFORNIA",
    "CO": "COLORADO", "CT": "CONNECTICUT", "DE": "DELAWARE", "DC": "DISTRICT OF COLUMBIA",
    "FL": "FLORIDA", "GA": "GEORGIA", "HI": "HAWAII", "ID": "IDAHO", "IL": "ILLINOIS",
    "IN": "INDIANA", "IA": "IOWA", "KS": "KANSAS", "KY": "KENTUCKY", "LA": "LOUISIANA",
    "ME": "MAINE", "MD": "MARYLAND", "MA": "MASSACHUSETTS", "MI": "MICHIGAN", "MN": "MINNESOTA",
    "MS": "MISSISSIPPI", "MO": "MISSOURI", "MT": "MONTANA", "NE": "NEBRASKA", "NV": "NEVADA",
    "NH": "NEW HAMPSHIRE", "NJ": "NEW JERSEY", "NM": "NEW MEXICO", "NY": "NEW YORK",
    "NC": "NORTH CAROLINA", "ND": "NORTH DAKOTA", "OH": "OHIO", "OK": "OKLAHOMA", "OR": "OREGON",
    "PA": "PENNSYLVANIA", "RI": "RHODE ISLAND", "SC": "SOUTH CAROLINA", "SD": "SOUTH DAKOTA",
    "TN": "TENNESSEE", "TX": "TEXAS", "UT": "UTAH", "VT": "VERMONT", "VA": "VIRGINIA",
    "WA": "WASHINGTON", "WV": "WEST VIRGINIA", "WI": "WISCONSIN", "WY": "WYOMING",
}

# Result file
RESULT_SHEET_PREFERRED = "Results"
DOC_COL = "documentNumber"            # column C
CHARGED_RATE_COL = "combinedRate"     # column I

# Output columns, in the same order as the manually validated Results tab (R:X)
OUT_X, OUT_CODE, OUT_STORE, OUT_STATE, OUT_PLAN, OUT_RATE, OUT_VALID = (
    "X", "Prism Store Number", "Store #", "State", "Tax Plan", "ADUSA Tax Rate", "Tax Rate Validation")
OUT_COLUMNS = [OUT_X, OUT_CODE, OUT_STORE, OUT_STATE, OUT_PLAN, OUT_RATE, OUT_VALID]
# Manual review columns – not needed for the automated check, removed from the output
DROP_COLUMNS = ["Preparer", "Preparer Comments", "Approver", "Approver Comments"]
STATUS_COL = "Match Status"

LEGACY_SUFFIX = {"AHOLD": "AH", "DELHAIZE": "DA"}   # naming convention of split ATC Matrix columns
NO_TAX_VALUES = {"NT"}

# ATC Matrix cells with two plans, e.g. '2,3' or '1,3':
#   "first" -> the first listed plan is the expected rate (matches every NC / VA / KY row
#              and all but one SC row in the ATC 320002 Delhaize results)
#   "any"   -> TRUE if the charged rate equals ANY listed plan (more lenient)
MULTI_PLAN_RULE = "first"
RATE_DECIMALS = 6                                   # full-precision comparison (0.0635 != 0.064)
RATE_FORMAT = "0.0####"

# Match Status labels
OK = "OK"
S_BAD_DOC = "INVALID DOCUMENT NUMBER"
S_NO_PRISM = "LOCATION CODE NOT IN PRISM"
S_NO_STORE = "NO STORE # IN PRISM LOCATION NAME"
S_NO_RATES_LOC = "STORE NOT IN TAX RATES"
S_NO_STATE = "STATE NOT FOUND"
S_NO_ATC_ROW = "ATC # NOT IN ATC MATRIX"
S_NO_ATC_COL = "STATE NOT IN ATC MATRIX"
S_NO_LEGACY = "LEGACY UNKNOWN FOR SPLIT STATE"
S_NO_PLAN = "NO TAX PLAN IN ATC MATRIX"
S_NO_RATE = "TAX PLAN RATE NOT DEFINED FOR STORE"
S_NO_CHARGED = "NO combinedRate IN RESULT"
S_FALLBACK = "state from PRISM, store not in Tax Rates"
S_CLOSED = "store marked closed in Tax Rates"
S_MISMATCH = "RATE MISMATCH"


# =============================================================================
# Helpers
# =============================================================================
def is_blank(v) -> bool:
    return v is None or (isinstance(v, float) and pd.isna(v)) or (isinstance(v, str) and not v.strip())


def norm_text(v) -> str:
    """'WV - AH ' -> 'WV-AH'; blanks -> ''."""
    return "" if is_blank(v) else re.sub(r"\s+", "", str(v)).upper()


def norm_key(v) -> str:
    """Numeric keys compared without leading zeros / decimals: '0600', 600, 600.0 -> '600'."""
    t = norm_text(v)
    if not t:
        return ""
    try:
        return str(int(float(t)))
    except ValueError:
        return t


def to_number(v):
    try:
        return None if is_blank(v) else float(v)
    except (TypeError, ValueError):
        return None


def _alts(label) -> list[str]:
    return [label] if isinstance(label, str) else list(label)


def _describe(label) -> str:
    return " or ".join(f"'{a}'" for a in _alts(label))


def find_header_row(raw: pd.DataFrame, required: list, max_scan: int = 25) -> int:
    """Row containing every required label; each label may be a list of alternatives."""
    for i in range(min(max_scan, len(raw))):
        row = {norm_text(v) for v in raw.iloc[i].tolist()}
        if all(any(norm_text(a) in row for a in _alts(r)) for r in required):
            return i
    raise ValueError(f"no header row with columns {', '.join(_describe(r) for r in required)} "
                     f"found in the first {max_scan} rows")


def find_sheet(xls: pd.ExcelFile, candidates, purpose: str) -> str:
    """First tab from the candidates present in the workbook, else a descriptive error."""
    names = _alts(candidates)
    found = next((s for s in names if s in xls.sheet_names), None)
    if found is None:
        raise ValueError(f"no {purpose} tab found. Looked for: {', '.join(repr(s) for s in names)}. "
                         f"Workbook tabs: {', '.join(repr(s) for s in xls.sheet_names) or 'none'}")
    return found


def read_table(xls: pd.ExcelFile, sheet: str, required: list) -> pd.DataFrame:
    raw = pd.read_excel(xls, sheet_name=sheet, header=None, dtype=object)
    try:
        h = find_header_row(raw, required)
    except ValueError as error:
        raise ValueError(f"tab '{sheet}': {error}") from error
    headers = [f"_col{i}" if is_blank(v) else str(v).strip() for i, v in enumerate(raw.iloc[h])]
    df = raw.iloc[h + 1:].copy()
    df.columns = headers
    duplicates = pd.Index([norm_text(header) for header in headers]).duplicated()
    duplicate_headers = [header for header, duplicate in zip(headers, duplicates) if duplicate]
    if duplicate_headers:
        logger.warning("Duplicate columns in reference tab '%s': %s. Using the first occurrence of each.",
                       sheet, ", ".join(duplicate_headers))
    return df.loc[:, ~duplicates].dropna(how="all").reset_index(drop=True)


def col(df: pd.DataFrame, label) -> str:
    """Column matching the label (or any of a list of alternative labels)."""
    for alt in _alts(label):
        for c in df.columns:
            if norm_text(c) == norm_text(alt):
                return c
    present = [str(c) for c in df.columns if not str(c).startswith("_col")]
    raise ColumnNotFoundError(f"column {_describe(label)} not found. Columns present: {', '.join(present) or 'none'}")


class ColumnNotFoundError(KeyError):
    """KeyError whose text is readable (plain KeyError wraps the message in quotes)."""

    def __str__(self) -> str:
        return str(self.args[0]) if self.args else ""


DOC_RE = re.compile(r"^\s*([A-Za-z0-9]+)\s*-\s*(\d+)\s*$")
STORE_HASH_RE = re.compile(r"#\s*(\d+)")
STORE_LAST_RE = re.compile(r"(\d+)(?!.*\d)")


def split_doc(doc) -> tuple[str, str]:
    m = DOC_RE.match("" if is_blank(doc) else str(doc))
    return (m.group(1).upper(), norm_key(m.group(2))) if m else ("", "")


def store_from_name(name) -> str:
    text = "" if is_blank(name) else str(name)
    m = STORE_HASH_RE.search(text) or STORE_LAST_RE.search(text)
    return norm_key(m.group(1)) if m else ""


# =============================================================================
# Reference data (built once, then used as dict lookups for every row)
# =============================================================================
class Reference:
    """All lookups from ONE ATC workbook (Ahold or Delhaize layout)."""

    def __init__(self, path: Path, store_list_sheet=PRISM_SHEET):
        self.path = path
        self.store_list_sheet = store_list_sheet
        self.prism: dict[str, dict] = {}
        self.rates: dict[str, dict] = {}
        self.atc: dict[str, dict[str, str]] = {}
        self.split_states: set[str] = set()
        self.company_legacy: dict[str, str] = dict(DEFAULT_COMPANY_LEGACY)
        self.abbr_to_name: dict[str, str] = dict(US_STATES)
        self.name_to_abbr: dict[str, str] = {v: k for k, v in US_STATES.items()}
        self.file_legacy = next((l for l in LEGACY_SUFFIX if l in path.name.upper()), "")

        if not path.is_file():
            raise FileNotFoundError(f"comparison reference workbook not found: {path}")
        try:
            xls = pd.ExcelFile(path)
        except Exception as error:
            raise ValueError(f"comparison reference '{path.name}' could not be opened as an Excel workbook: {error}") from error
        with xls:
            steps = [("ATC matrix", self._load_atc), ("store list", self._load_prism), ("tax rates", self._load_rates)]
            if LOOKUP_SHEET in xls.sheet_names:
                steps.append(("Vlookup table", self._load_vlookup))
            for step, loader in steps:
                try:
                    loader(xls)
                except Exception as error:
                    raise ValueError(f"comparison reference '{path.name}' ({step}): {error}") from error
        print(f"  reference: {len(self.prism)} locations in '{self.store_list_used}' | {len(self.rates)} stores in '{self.rates_sheet}' "
              f"(rates {'in %' if self.rate_scale == 100 else 'as decimals'}) | ATC # {', '.join(sorted(self.atc))}")

    def _load_atc(self, xls) -> None:
        atc = read_table(xls, find_sheet(xls, ATC_SHEET, "ATC matrix"), [ATC_ID])
        id_col = col(atc, ATC_ID)
        for _, r in atc.iterrows():
            key = norm_key(r[id_col])
            if key and key not in self.atc:
                self.atc[key] = {norm_text(c): norm_text(v) for c, v in r.items() if c != id_col and not is_blank(v)}
        self.all_atc_columns = {c for row in self.atc.values() for c in row}
        self.split_states = {c.split("-")[0] for c in self.all_atc_columns if re.fullmatch(r"[A-Z]{2}-[A-Z]+", c)}

    def _load_prism(self, xls) -> None:
        self.store_list_used = find_sheet(xls, self.store_list_sheet, "store list")
        p = read_table(xls, self.store_list_used, [PRISM_CODE, PRISM_NAME])
        c_code, c_name = col(p, PRISM_CODE), col(p, PRISM_NAME)
        c_tax, c_state = col(p, PRISM_TAXPAYER), col(p, PRISM_STATE)
        for _, r in p.iterrows():
            code = norm_text(r[c_code])
            if code and code not in self.prism:
                # New template: a numeric Location Code is the store number itself (02604 -> 2604).
                # Old template: letters (PDZ), so the number comes from Location Name (#600).
                store = norm_key(code) if code.isdigit() else store_from_name(r[c_name])
                self.prism[code] = {"store": store,
                                    "taxpayer": norm_key(r[c_tax]),
                                    "state_name": str(r[c_state]).strip().upper() if not is_blank(r[c_state]) else ""}

    def _load_rates(self, xls) -> None:
        self.rates_sheet = find_sheet(xls, RATES_SHEETS, "tax rates")
        t = read_table(xls, self.rates_sheet, [RATES_LOCATION, RATES_STATE])
        c_loc, c_state = col(t, RATES_LOCATION), col(t, RATES_STATE)

        plan_cols = {}
        for c in t.columns:
            m = PLAN_COL_RE.match(norm_key(c)) or PLAN_COL_RE.match(norm_text(c))
            if m:
                plan_cols[str(int(m.group(1)))] = c

        # Percent table (7, 6.625) or decimal table (0.07, 0.06625)?
        values = pd.to_numeric(t[list(plan_cols.values())].stack(), errors="coerce").dropna()
        self.rate_scale = 100 if (not values.empty and values.max() > 1) else 1

        for _, r in t.iterrows():
            loc = norm_key(r[c_loc])
            if not loc or loc in self.rates:
                continue
            raw_state = norm_text(r[c_state])                       # 'NC', 'NC-CLOS', 'NH-CLOS-GO'
            plans = {}
            for k, c in plan_cols.items():
                v = to_number(r[c])
                plans[k] = None if v is None else v / self.rate_scale
            self.rates[loc] = {"state": raw_state.split("-")[0],
                               "closed": CLOSED_MARKER in raw_state,
                               "plans": plans}

    def _load_vlookup(self, xls) -> None:
        v = read_table(xls, LOOKUP_SHEET, [LOOKUP_COMPANY, LOOKUP_STATE])
        for c, l in zip(v[col(v, LOOKUP_COMPANY)], v[col(v, LOOKUP_LEGACY)]):
            if norm_key(c) and norm_text(l):
                self.company_legacy[norm_key(c)] = norm_text(l)
        for st, a in zip(v[col(v, LOOKUP_STATE)], v[col(v, LOOKUP_ABBR)]):
            if norm_text(st) and norm_text(a):
                self.name_to_abbr[str(st).strip().upper()] = norm_text(a)
                self.abbr_to_name[norm_text(a)] = str(st).strip().upper()

    def coverage(self, codes: list[str]) -> float:
        """Share of location codes found in this workbook's PRISM list (used to pair result files)."""
        codes = [c for c in codes if c]
        return sum(c in self.prism for c in codes) / len(codes) if codes else 0.0

    # ------------------------------------------------------------------ #
    def evaluate(self, doc, charged) -> dict:
        """Run the full chain for one result row."""
        out = {OUT_X: "X", OUT_CODE: None, OUT_STORE: None, OUT_STATE: None,
               OUT_PLAN: None, OUT_RATE: None, OUT_VALID: "NOT VALIDATED", STATUS_COL: OK}

        code, atc_id = split_doc(doc)
        if not code:
            out[STATUS_COL] = S_BAD_DOC
            return out
        out[OUT_CODE] = code

        prism = self.prism.get(code)
        if not prism:
            out[STATUS_COL] = S_NO_PRISM
            return out
        store = prism["store"]
        if not store:
            out[STATUS_COL] = S_NO_STORE
            return out
        out[OUT_STORE] = int(store) if store.isdigit() else store

        rate_row = self.rates.get(store)
        notes = []
        if rate_row and rate_row["state"]:
            abbr = rate_row["state"]
            if rate_row["closed"]:
                notes.append(S_CLOSED)
        else:                                    # flagged fallback: PRISM Main Division
            abbr = self.name_to_abbr.get(prism["state_name"], "")
            notes.append(S_FALLBACK)
        note = "; ".join(notes)
        if not abbr:
            out[STATUS_COL] = S_NO_STATE
            return out
        out[OUT_STATE] = self.abbr_to_name.get(abbr, abbr)

        matrix_row = self.atc.get(atc_id)
        if matrix_row is None:
            out[STATUS_COL] = S_NO_ATC_ROW
            return out

        column = abbr
        if abbr in self.split_states:
            legacy = self.company_legacy.get(prism["taxpayer"]) or self.file_legacy
            suffix = LEGACY_SUFFIX.get(legacy)
            if not suffix:
                out[STATUS_COL] = S_NO_LEGACY
                return out
            column = f"{abbr}-{suffix}"
        if column not in matrix_row:
            out[STATUS_COL] = S_NO_ATC_COL if column not in self.all_atc_columns else S_NO_PLAN
            return out

        plan = matrix_row[column]
        out[OUT_PLAN] = int(plan) if plan.isdigit() else plan
        charged = to_number(charged)

        if plan in NO_TAX_VALUES:
            expected = 0.0
        elif rate_row is None:
            out[STATUS_COL] = S_NO_RATES_LOC
            return out
        else:
            # A matrix cell can hold one plan ('2') or several ('2,3', '1,3').
            plans = [p for p in re.split(r"[,/&;]|OR", plan) if p]
            rates = {p: rate_row["plans"].get(norm_key(p)) for p in plans}
            defined = {p: r for p, r in rates.items() if r is not None}
            if not defined:
                out[STATUS_COL] = f"{S_NO_RATE} (plan {plan})"
                return out
            if len(plans) == 1:
                expected = defined[plans[0]]
            else:
                if MULTI_PLAN_RULE == "any" and charged is not None:
                    hit = next((p for p, r in defined.items()
                                if round(charged, RATE_DECIMALS) == round(r, RATE_DECIMALS)), None)
                    used = hit or next(iter(defined))
                else:                                   # "first": the first listed plan with a rate
                    used = next(iter(defined))
                expected = defined[used]
                notes.append(f"plan {used} used of {plan}")
                note = "; ".join(notes)
        out[OUT_RATE] = expected

        if charged is None:
            out[STATUS_COL] = S_NO_CHARGED
            return out
        out[OUT_VALID] = round(charged, RATE_DECIMALS) == round(expected, RATE_DECIMALS)
        if out[OUT_VALID]:
            out[STATUS_COL] = f"{OK} ({note})" if note else OK
        else:
            detail = f"combinedRate {charged:g} vs ADUSA Tax Rate {expected:g}"
            out[STATUS_COL] = f"{S_MISMATCH} – {detail}" + (f" ({note})" if note else "")
        return out


# =============================================================================
# Result files
# =============================================================================
def find_result_sheet(path: Path) -> tuple[str, int]:
    """Return (sheet name, 0-based header row) of the sheet holding documentNumber."""
    with pd.ExcelFile(path) as xls:
        order = sorted(xls.sheet_names, key=lambda s: s != RESULT_SHEET_PREFERRED)
        for s in order:
            raw = pd.read_excel(xls, sheet_name=s, header=None, dtype=object, nrows=25)
            try:
                return s, find_header_row(raw, [DOC_COL, CHARGED_RATE_COL])
            except ValueError:
                continue
    raise ValueError(f"no sheet with '{DOC_COL}' and '{CHARGED_RATE_COL}' headers")


def read_manual_values(path: Path, sheet: str, header_row: int) -> pd.DataFrame:
    """Cached (manually validated) values already in the result sheet, if any."""
    df = pd.read_excel(path, sheet_name=sheet, header=header_row, dtype=object)
    df.columns = [str(c).strip() for c in df.columns]
    return df


HDR_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
BODY = Font(name="Arial", size=10)
RED = PatternFill("solid", fgColor="F8CBAD")
YELLOW = PatternFill("solid", fgColor="FFE699")


def ensure_column(ws, header_row: int, name: str) -> int:
    for c in ws[header_row]:
        if norm_text(c.value) == norm_text(name):
            return c.column
    new = max((c.column for c in ws[header_row] if not is_blank(c.value)), default=0) + 1
    cell = ws.cell(header_row, new, name)
    cell.font, cell.fill = HDR_FONT, HDR_FILL
    return new


def process_result_file(path: Path, ref: Reference, ts: str, output_dir: Path | None = None) -> Path:
    print(f"\nProcessing {path.name}")
    if path.suffix.lower() == ".csv":          # convert to xlsx so it can be formatted
        tmp = Path(tempfile.mkdtemp()) / f"{path.stem}.xlsx"
        pd.read_csv(path, dtype=object).to_excel(tmp, index=False, sheet_name=RESULT_SHEET_PREFERRED)
        path = tmp

    sheet, h0 = find_result_sheet(path)
    manual = read_manual_values(path, sheet, h0)
    doc_c, rate_c = col(manual, DOC_COL), col(manual, CHARGED_RATE_COL)

    results = [ref.evaluate(d, r) if not is_blank(d) else None
               for d, r in zip(manual[doc_c], manual[rate_c])]

    wb = openpyxl.load_workbook(path)
    ws = wb[sheet]
    hr = h0 + 1                                   # openpyxl rows are 1-based
    drop = {norm_text(n) for n in DROP_COLUMNS}
    for c in sorted((c.column for c in ws[hr] if norm_text(c.value) in drop), reverse=True):
        ws.delete_cols(c)                         # right to left so positions don't shift
    # New template calls column S "Store Number" instead of "Prism Store Number"
    headers = {norm_text(c.value) for c in ws[hr]}
    alias = ({OUT_CODE: "Store Number"}
             if norm_text(OUT_CODE) not in headers and norm_text("Store Number") in headers else {})
    col_idx = {name: ensure_column(ws, hr, alias.get(name, name)) for name in OUT_COLUMNS + [STATUS_COL]}
    charged_idx = ensure_column(ws, hr, CHARGED_RATE_COL)

    for i, res in enumerate(results):
        r = hr + 1 + i
        if res is None:
            continue
        for name in OUT_COLUMNS + [STATUS_COL]:
            cell = ws.cell(r, col_idx[name], res[name])
            cell.font = BODY
            if name == OUT_RATE:
                cell.number_format = RATE_FORMAT
        ws.cell(r, charged_idx).number_format = RATE_FORMAT
        fill = RED if res[OUT_VALID] is False or not res[STATUS_COL].startswith(OK) else (
            YELLOW if res[STATUS_COL] != OK else None)
        if fill:
            for name in (OUT_VALID, STATUS_COL):
                ws.cell(r, col_idx[name]).fill = fill
    ws.column_dimensions[get_column_letter(col_idx[STATUS_COL])].width = 45
    ws.freeze_panes = ws.cell(hr + 1, 1)

    valid = [x for x in results if x]
    add_summary(wb, path.name, valid)
    add_reconciliation(wb, manual, doc_c, results)

    for extra in ("Mapping", "Mapping Logic"):   # never ship a mapping tab
        if extra in wb.sheetnames:
            del wb[extra]

    destination = Path(output_dir) if output_dir is not None else OUTPUT_DIR
    destination.mkdir(parents=True, exist_ok=True)
    dst = destination / f"{path.stem}_Validated_{ts}.xlsx"
    wb.save(dst)
    wb.close()
    n_true = sum(x[OUT_VALID] is True for x in valid)
    n_false = sum(x[OUT_VALID] is False for x in valid)
    print(f"  rows: {len(valid)} | TRUE: {n_true} | FALSE: {n_false} | not validated: {len(valid) - n_true - n_false}")
    print(f"  saved: {dst}")
    return dst


def write_table(ws, start_row: int, headers: list[str], rows: list[list]) -> None:
    for j, h in enumerate(headers, 1):
        c = ws.cell(start_row, j, h)
        c.font, c.fill = HDR_FONT, HDR_FILL
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = max(ws.column_dimensions[get_column_letter(j)].width or 0, 18)
    for i, row in enumerate(rows, start_row + 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.font = BODY
            if isinstance(v, float):
                c.number_format = RATE_FORMAT


def add_summary(wb, source: str, results: list[dict]) -> None:
    if "Summary" in wb.sheetnames:
        del wb["Summary"]
    ws = wb.create_sheet("Summary", 0)
    ws["A1"], ws["A1"].font = f"ATC Validation Summary – {source}", Font(name="Arial", size=12, bold=True)
    ws["A2"], ws["A2"].font = f"Run: {datetime.now():%Y-%m-%d %H:%M}", Font(name="Arial", size=9, italic=True)
    total = len(results)
    counts = [["Rows processed", total],
              ["Tax Rate Validation = TRUE", sum(r[OUT_VALID] is True for r in results)],
              ["Tax Rate Validation = FALSE", sum(r[OUT_VALID] is False for r in results)],
              ["Not validated", sum(r[OUT_VALID] == "NOT VALIDATED" for r in results)]]
    write_table(ws, 4, ["Measure", "Count"], counts)
    status = pd.Series([r[STATUS_COL] for r in results]).value_counts()
    write_table(ws, 10, [STATUS_COL, "Count"], [[k, int(v)] for k, v in status.items()])
    ws.column_dimensions["A"].width = 55


def add_reconciliation(wb, manual: pd.DataFrame, doc_c: str, results: list) -> None:
    """Compare against values already in the file (the manually validated Results tab)."""
    present = {n: c for n in (OUT_PLAN, OUT_RATE, OUT_VALID) for c in manual.columns if norm_text(c) == norm_text(n)}
    if OUT_VALID not in present or manual[present[OUT_VALID]].dropna().empty:
        return
    if "Reconciliation" in wb.sheetnames:
        del wb["Reconciliation"]
    ws = wb.create_sheet("Reconciliation", 1)
    rows, agree = [], 0
    for i, res in enumerate(results):
        if res is None:
            continue
        m_valid = manual.at[i, present[OUT_VALID]]
        m_rate = manual.at[i, present[OUT_RATE]] if OUT_RATE in present else None
        m_plan = manual.at[i, present[OUT_PLAN]] if OUT_PLAN in present else None
        m_valid_n = m_valid if isinstance(m_valid, bool) else ("#N/A" if is_blank(m_valid) or "N/A" in str(m_valid) else str(m_valid))
        same = m_valid_n == res[OUT_VALID]
        agree += same
        rows.append([manual.at[i, doc_c], m_plan, to_number(m_rate), m_valid_n,
                     res[OUT_PLAN], res[OUT_RATE], res[OUT_VALID], "Yes" if same else "NO", res[STATUS_COL]])
    ws["A1"] = f"Script vs manual validation: {agree} of {len(rows)} rows agree"
    ws["A1"].font = Font(name="Arial", size=12, bold=True)
    write_table(ws, 3, [DOC_COL, "Manual Tax Plan", "Manual ADUSA Tax Rate", "Manual Validation",
                        "Script Tax Plan", "Script ADUSA Tax Rate", "Script Validation", "Agree?", STATUS_COL], rows)
    for r in range(4, 4 + len(rows)):
        if ws.cell(r, 8).value == "NO":
            for c in range(1, 10):
                ws.cell(r, c).fill = YELLOW
    ws.column_dimensions["I"].width = 45
    ws.freeze_panes = "B4"
    print(f"  Automation Summarry : {agree}/{len(rows)} agree")


# =============================================================================
# Main
# =============================================================================
def is_reference(path: Path) -> bool:
    try:
        return ATC_SHEET in pd.ExcelFile(path).sheet_names
    except Exception:
        return False


def result_codes(path: Path) -> list[str]:
    """Location codes in a result file, used to pick the matching ATC workbook."""
    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path, dtype=object)
    else:
        sheet, h0 = find_result_sheet(path)
        df = pd.read_excel(path, sheet_name=sheet, header=h0, dtype=object)
    return [split_doc(d)[0] for d in df[col(df, DOC_COL)]]


def main() -> None:
    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    files = sorted(p for p in INPUT_DIR.iterdir()
                   if p.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"} and not p.name.startswith("~$"))
    ref_paths = [p for p in files if p.suffix.lower() != ".csv" and is_reference(p)]
    if not ref_paths:
        sys.exit(f"No ATC workbook (with an '{ATC_SHEET}' tab) found in {INPUT_DIR}")
    others = [p for p in files if p not in ref_paths]
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")

    # Each ATC workbook is its own reference (Ahold and Delhaize are never mixed)
    refs = {}
    for p in ref_paths:
        print(f"\nLoading {p.name}")
        try:
            refs[p] = Reference(p, STORE_LIST_SHEETS)
        except Exception as exc:
            print(f"  ERROR loading reference: {exc}")

    # Work list: separate result files paired with the best-matching workbook,
    # otherwise each workbook's own Results tab.
    jobs = []
    for p in others:
        try:
            codes = result_codes(p)
            best = max(refs.values(), key=lambda r: r.coverage(codes))
            print(f"\n{p.name} -> matched to {best.path.name} ({best.coverage(codes):.0%} of locations found)")
            jobs.append((p, best))
        except Exception as exc:
            print(f"\n  ERROR reading {p.name}: {exc}")
    if not others:
        jobs = [(p, r) for p, r in refs.items()]

    for p, ref in jobs:
        try:
            process_result_file(p, ref, ts)
        except Exception as exc:                  # one bad file doesn't stop the others
            print(f"  ERROR in {p.name}: {exc}")
    print("\nDone.")


if __name__ == "__main__":
    main()
