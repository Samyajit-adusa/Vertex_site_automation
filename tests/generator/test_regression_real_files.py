"""Optional: if real master workbooks are in a mode's masters folder, generating the approved code and
date must reproduce the approved BCI Template tab exactly, and a new code may change only E, F and I."""
import pandas as pd
import pytest

from automation import modes
from automation.bci.config import load_settings
from automation.bci.master_data import load_masters
from automation.bci.rules import build_rows

_, MODES = modes.load_modes()
# Location codes such as "02604" are text in Excel; keep them as text instead of letting pandas make them numbers.
TEXT_COLUMNS = {"Destination Location Code": str}


def mode_masters(mode):
    return [p for p in mode.master_dir.glob("*.xlsx") if not p.name.startswith("~$")]


@pytest.mark.parametrize("mode", MODES.values(), ids=list(MODES))
def test_matches_approved_bci_template(mode):
    if not mode_masters(mode):
        pytest.skip(f"no real master files in {mode.master_dir}")
    settings = load_settings().override(master_dir=str(mode.master_dir))
    for wb in load_masters(settings).workbooks:
        approved = pd.read_excel(wb.path, sheet_name="BCI Template", converters=TEXT_COLUMNS)
        doc_date = pd.Timestamp(approved["Document Date"].iloc[0]).date()

        same, _ = build_rows(wb, wb.base_code, doc_date, settings)
        assert same.astype(str).equals(approved.astype(str)), wb.path.name

        new, _ = build_rows(wb, "999999", doc_date.replace(day=2), settings)
        changed = {c for c in new.columns if not new[c].astype(str).equals(approved[c].astype(str))}
        assert changed == {"Document Date", "Document Number", "Product Class Code"}, wb.path.name
