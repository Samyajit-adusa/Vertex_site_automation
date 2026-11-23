"""BCI business rules.

The approved BCI Template tab of each master workbook is the base. For a new Product Class Code
every row is kept exactly as it is (same stores, same Division Codes, same constants) and only
the dynamic columns change:

    E  Document Date       -> resolved document date
    I  Product Class Code  -> requested code
    F  Document Number     -> recalculated as <Destination Location Code>-<Product Class Code>
                              (it is a formula of H and I in the approved template)

Which columns are dynamic is set in config.json (template.dynamic_columns).
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date

import pandas as pd

from .config import Settings
from .errors import SourceDataError, TemplateValidationError
from .master_data import MasterWorkbook


@dataclass
class BuildStats:
    base_rows: int = 0
    warnings: list[str] = field(default_factory=list)


def as_output_value(code: str):
    """Keep Product Class Code numeric in the file when it is numeric (as in the approved template)."""
    return int(code) if code.isdigit() else code


def build_rows(master: MasterWorkbook, product_class_code: str, document_date: date,
               settings: Settings) -> tuple[pd.DataFrame, BuildStats]:
    tpl = settings.section("template")
    dyn, der = tpl["dynamic_columns"], tpl["derived_columns"]
    rows = master.base_rows.copy()
    stats = BuildStats(base_rows=len(rows))
    if rows.empty:
        raise SourceDataError(f"No rows in the BCI Template of {master.path.name}")

    rows[dyn["document_date"]] = pd.Timestamp(document_date)
    rows[dyn["product_class_code"]] = as_output_value(product_class_code)
    rows[der["document_number"]] = [
        tpl["document_number_pattern"].format(location_code=str(loc).strip(), product_class_code=product_class_code)
        for loc in rows[der["location_code"]]]
    return rows[tpl["columns"]].reset_index(drop=True), stats


def validate_template(rows: pd.DataFrame, product_class_code: str, settings: Settings,
                      stats: BuildStats) -> None:
    """Checks run BEFORE anything is written, so no partial/corrupted file is ever produced."""
    tpl = settings.section("template")
    problems = []

    if list(rows.columns) != tpl["columns"]:
        problems.append("column order differs from the template definition")
    if rows.empty:
        problems.append("no rows")
    blank = rows.isna() | rows.astype(str).apply(lambda s: s.str.strip() == "")
    if blank.any().any():
        cols = [c for c in rows.columns if blank[c].any()]
        problems.append(f"blank values in {cols}")
    pcc_col = tpl["dynamic_columns"]["product_class_code"]
    doc_col = tpl["derived_columns"]["document_number"]
    if not (rows[pcc_col].astype(str) == product_class_code).all():
        problems.append("Product Class Code mismatch")

    expected_doc = re.compile(re.escape(tpl["document_number_pattern"])
                              .replace(re.escape("{location_code}"), r"[A-Za-z0-9]+")
                              .replace(re.escape("{product_class_code}"), re.escape(product_class_code)))
    bad_docs = rows.loc[~rows[doc_col].astype(str).str.fullmatch(expected_doc), doc_col]
    if len(bad_docs):
        problems.append(f"malformed Document Numbers e.g. {bad_docs.head(3).tolist()}")

    dups = rows.loc[rows[doc_col].duplicated(keep=False), doc_col].unique().tolist()
    if dups:
        policy = tpl.get("duplicate_document_numbers", "warn")
        message = f"Duplicate Document Numbers (carried over from the approved template): {dups}"
        if policy == "error":
            problems.append(message)
        else:
            stats.warnings.append(message)

    if problems:
        raise TemplateValidationError("; ".join(problems))
