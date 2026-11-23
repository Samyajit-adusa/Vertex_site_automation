import logging

import pandas as pd
import pytest
from openpyxl import Workbook

from automation import comparison


@pytest.mark.parametrize(
    ("document", "expected"),
    [
        ("PDZ-100005", ("PDZ", "100005")),
        ("  pdz - 100005  ", ("PDZ", "100005")),
        ("01294-100005", ("01294", "100005")),
        ("1294-100005", ("1294", "100005")),
        ("0-100005", ("0", "100005")),
        ("aB12-000100005", ("AB12", "100005")),
        ("12aB-100005", ("12AB", "100005")),
        (None, ("", "")),
        ("", ("", "")),
        ("-100005", ("", "")),
        ("ABC-", ("", "")),
        ("ABC-NOTNUMERIC", ("", "")),
        ("AB_12-100005", ("", "")),
        ("AB-12-100005", ("", "")),
        ("ABC-100005-extra", ("", "")),
    ],
)
def test_split_doc_supports_numeric_and_alphanumeric_locations(document, expected):
    assert comparison.split_doc(document) == expected


def test_read_table_uses_first_equivalent_header_even_if_blank(tmp_path, caplog):
    path = tmp_path / "duplicate_headers.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "B&M Store List"
    sheet.append(["Location Code", "Location Code", " location CODE ", "Location Name",
                  "LOCATION NAME", "Taxpayer Code"])
    sheet.append(["01294", "99999", "88888", "Store #1", "Store #2", 2000])
    sheet.append([None, "77777", "66666", "Store #3", "Store #4", 2000])
    workbook.save(path)
    workbook.close()

    with caplog.at_level(logging.WARNING, logger="vertex.comparison"), pd.ExcelFile(path) as xls:
        table = comparison.read_table(xls, sheet.title, ["Location Code", "Location Name"])

    assert table.columns.tolist() == ["Location Code", "Location Name", "Taxpayer Code"]
    assert table.loc[0, "Location Code"] == "01294"
    assert table.loc[0, "Location Name"] == "Store #1"
    assert pd.isna(table.loc[1, "Location Code"])
    assert "B&M Store List" in caplog.text
    assert "first" in caplog.text.lower()


@pytest.mark.parametrize("suffix", [".csv", ".xlsx"])
def test_result_codes_preserve_numeric_identifiers_for_reference_pairing(tmp_path, suffix):
    path = tmp_path / f"results{suffix}"
    data = pd.DataFrame({
        "documentNumber": ["01294-100005", "aB12-100005", "PDZ-100005", "bad"],
        "combinedRate": [0.06, 0.06, 0.06, 0.06],
    })
    if suffix == ".csv":
        data.to_csv(path, index=False)
    else:
        data.to_excel(path, index=False, sheet_name="Results")

    assert comparison.result_codes(path) == ["01294", "AB12", "PDZ", ""]


@pytest.mark.parametrize("valid", [True, False])
def test_find_result_sheet_closes_workbook(tmp_path, monkeypatch, valid):
    path = tmp_path / "results.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Results"
    sheet.append(["documentNumber", "combinedRate"] if valid else ["unexpected"])
    workbook.save(path)
    workbook.close()

    opened, closed = [], []
    original_init = pd.ExcelFile.__init__
    original_close = pd.ExcelFile.close

    def track_init(xls, *args, **kwargs):
        original_init(xls, *args, **kwargs)
        opened.append(xls)

    def track_close(xls):
        closed.append(xls)
        original_close(xls)

    monkeypatch.setattr(pd.ExcelFile, "__init__", track_init)
    monkeypatch.setattr(pd.ExcelFile, "close", track_close)
    try:
        if valid:
            assert comparison.find_result_sheet(path) == ("Results", 0)
        else:
            with pytest.raises(ValueError, match="no sheet"):
                comparison.find_result_sheet(path)
        assert len(opened) == 1
        assert closed == opened
        path.unlink()
    finally:
        for xls in opened:
            if xls not in closed:
                original_close(xls)
