"""Shared fixtures: small synthetic master workbooks laid out like the real ones."""
from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook

from automation.bci.config import load_settings

TODAY = date(2026, 9, 30)

BCI_COLUMNS = ["Message Type", "Transaction Type", "Company Code", "Division Code", "Document Date",
               "Document Number", "Line Item Number", "Destination Location Code", "Product Class Code",
               "Quantity", "Unit Of Measure", "Extended Price"]


def make_master(path: Path, stores: list[tuple], atc_codes: dict[str, str] | None = None,
                base_code: int = 100005, base_date: date = date(2026, 9, 1)) -> Path:
    """Master workbook with an approved BCI Template tab. stores: (location code, division code)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "BCI Template"
    ws.append(BCI_COLUMNS)
    for loc, division in stores:
        ws.append(["Quotation", "Sale", "PRISM", division, base_date, f"{loc}-{base_code}", 1, loc,
                   base_code, 1, "EA", 100])
    if atc_codes is not None:
        atc = wb.create_sheet("ATC Matrix")
        atc.append([])
        atc.append([None, "Tax Code Matrix"])
        atc.append([])
        atc.append(["ATC #", "ATC  Description - Drop Down Boxes", "CT", "NJ"])
        for code, desc in atc_codes.items():
            atc.append([code, desc, 1, 1])
    wb.save(path)
    return path


AHOLD_STORES = [("PDZ", 2000), ("PSO", 2000), ("SHA", 2030)]
DELHAIZE_STORES = [("LRM", 2010), ("HBS", 2040), ("HBS", 2040)]      # duplicate as in the real file
ATC = {"100005": "Other Household Products  (Air fresheners, bleach)"}


@pytest.fixture
def workspace(tmp_path):
    master = tmp_path / "master"
    master.mkdir()
    make_master(master / "ATC_BCI_Ahold.xlsx", AHOLD_STORES, ATC)
    make_master(master / "ATC_BCI_Delhaize.xlsx", DELHAIZE_STORES, ATC)
    return tmp_path


@pytest.fixture
def settings(workspace):
    base = load_settings()
    return base.override(master_dir=str(workspace / "master"), output_dir=str(workspace / "output"),
                         log_dir=str(workspace / "logs"))
