"""Optional: if the real master workbooks are in master/, generating the approved code and date
must reproduce the approved BCI Template tab exactly, and a new code may change only E, F and I."""
from pathlib import Path

import pandas as pd
import pytest

from automation.bci.config import load_settings
from automation.bci.master_data import load_masters
from automation.bci.rules import build_rows

MASTERS = [p for p in load_settings().master_dir.glob("*.xlsx") if not p.name.startswith("~$")]


@pytest.mark.skipif(not MASTERS, reason="no real master files in master/")
def test_matches_approved_bci_template():
    settings = load_settings()
    for wb in load_masters(settings).workbooks:
        approved = pd.read_excel(wb.path, sheet_name="BCI Template")
        doc_date = pd.Timestamp(approved["Document Date"].iloc[0]).date()

        same, _ = build_rows(wb, wb.base_code, doc_date, settings)
        assert same.astype(str).equals(approved.astype(str)), wb.path.name

        new, _ = build_rows(wb, "999999", doc_date.replace(day=2), settings)
        changed = {c for c in new.columns if not new[c].astype(str).equals(approved[c].astype(str))}
        assert changed == {"Document Date", "Document Number", "Product Class Code"}, wb.path.name
