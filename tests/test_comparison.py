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


def make_reference(path, store_rows, atc_row, rate_rows):
    workbook = Workbook()
    stores = workbook.active
    stores.title = "B&M Store List"
    stores.append(["Location Code", "Location Name", "Taxpayer Code", "Main Division"])
    for row in store_rows:
        stores.append(row)
    atc = workbook.create_sheet("ATC Matrix")
    atc.append(["ATC #", *atc_row])
    atc.append([100005, *atc_row.values()])
    rates = workbook.create_sheet("Tax Rates")
    rates.append(["LOC", "STATE", "T_RATE1", "T_RATE2", "T_RATE3"])
    for row in rate_rows:
        rates.append(row)
    workbook.save(path)
    workbook.close()
    return comparison.Reference(path, "B&M Store List")


def test_numeric_location_code_is_the_store_number(tmp_path):
    ref = make_reference(tmp_path / "ref_Delhaize.xlsx",
                         [["02604", "Food Lion Store 9999", 2010, "North Carolina"],
                          ["PDZ", "Stop & Shop #600", 2000, "North Carolina"]],
                         {"NC": "1"}, [[2604, "NC", 7, 2, 0], [600, "NC", 4.75, 2, 0]])

    assert ref.prism["02604"]["store"] == "2604"
    assert ref.prism["PDZ"]["store"] == "600"
    result = ref.evaluate("02604-100005", 0.07)
    assert (result["Store #"], result["Tax Rate Validation"], result["Match Status"]) == (2604, True, "OK")


@pytest.mark.parametrize(("rule", "charged", "valid", "used"),
                         [("first", 0.02, True, "2"), ("first", 0.03, False, "2"), ("any", 0.03, True, "3")])
def test_multi_plan_matrix_cell(tmp_path, monkeypatch, rule, charged, valid, used):
    monkeypatch.setattr(comparison, "MULTI_PLAN_RULE", rule)
    ref = make_reference(tmp_path / "ref_Delhaize.xlsx", [["02604", "Store", 2010, "North Carolina"]],
                         {"NC": "2,3"}, [[2604, "NC", 7, 2, 3]])

    result = ref.evaluate("02604-100005", charged)

    assert result["Tax Plan"] == "2,3"
    assert result["Tax Rate Validation"] is valid
    assert f"plan {used} used of 2,3" in result["Match Status"]


def test_multi_plan_without_any_defined_rate_is_not_validated(tmp_path):
    ref = make_reference(tmp_path / "ref_Delhaize.xlsx", [["02604", "Store", 2010, "North Carolina"]],
                         {"NC": "4,5"}, [[2604, "NC", 7, 2, 3]])

    result = ref.evaluate("02604-100005", 0.02)

    assert result["Tax Rate Validation"] == "NOT VALIDATED"
    assert result["Match Status"] == "TAX PLAN RATE NOT DEFINED FOR STORE (plan 4,5)"


def test_store_number_header_is_reused_for_location_code(tmp_path):
    ref = make_reference(tmp_path / "ref_Delhaize.xlsx", [["02604", "Store", 2010, "North Carolina"]],
                         {"NC": "1"}, [[2604, "NC", 7, 2, 3]])
    results = tmp_path / "results.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Results"
    sheet.append(["documentNumber", "combinedRate", "X", "Store Number"])
    sheet.append(["02604-100005", 0.07, None, None])
    workbook.save(results)
    workbook.close()

    output = comparison.process_result_file(results, ref, "20261228_000000", tmp_path / "out")

    with pd.ExcelFile(output) as xls:
        table = pd.read_excel(xls, "Results", dtype=object)
    assert "Prism Store Number" not in table.columns
    assert table.loc[0, "Store Number"] == "02604"
    assert table.loc[0, "Tax Rate Validation"] == True
