import pytest
from openpyxl import load_workbook

from automation.bci import writer
from automation.bci.errors import RequestValidationError
from automation.bci.service import BCIService
from conftest import AHOLD_STORES, ATC, TODAY, make_master


def sep(settings):
    """Separate-file mode: one file per code per legacy."""
    return settings.override(output={**settings.section("output"), "combine_legacies": False})


def run(settings, codes, date="2026-09-01", current=False):
    return BCIService(settings).generate(
        {"product_class_codes": codes, "document_date": date, "use_current_date": current}, today=TODAY)


def test_one_file_per_code_per_legacy(settings):
    settings = sep(settings)
    resp = run(settings, ["100005", "100010"])
    assert resp["status"] == "SUCCESS" and resp["document_date"] == "2026-09-01"
    for result in resp["results"]:
        assert {t["legacy"] for t in result["templates"]} == {"Ahold", "Delhaize"}
        for t in result["templates"]:
            path = settings.output_dir / t["file_path"]
            assert path.exists() and t["action"] == "CREATED"
            ws = load_workbook(path)["BCI Template"]
            assert ws["F2"].value.endswith(result["product_class_code"])
    names = {t["file_name"] for r in resp["results"] for t in r["templates"]}
    assert "ATC_100005_Other_Household_Products_BCI_Ahold.xlsx" in names
    assert "ATC_100010_BCI_Delhaize.xlsx" in names          # new code: no ATC description


def test_current_date_mode(settings):
    resp = run(settings, ["100005"], date=None, current=True)
    assert resp["date_mode"] == "CURRENT" and resp["document_date"] == TODAY.isoformat()


def test_invalid_code_does_not_stop_others(settings):
    resp = run(settings, ["100005", "ABC", "999999"])
    status = {r["product_class_code"]: r for r in resp["results"]}
    assert resp["status"] == "PARTIAL_SUCCESS"
    assert status["100005"]["status"] == "SUCCESS"
    assert status["999999"]["status"] == "SUCCESS"            # any valid 6-digit code is allowed
    assert status["ABC"]["error"]["code"] == "INVALID_PRODUCT_CLASS_CODE"


def test_optional_atc_matrix_requirement(settings):
    strict = settings.override(product_class_code={"require_in_atc_matrix": True})
    resp = run(strict, ["999999"])
    assert resp["results"][0]["error"]["code"] == "PRODUCT_CLASS_CODE_NOT_FOUND"


def test_request_level_errors(settings):
    with pytest.raises(RequestValidationError):
        run(settings, [])
    with pytest.raises(RequestValidationError):
        run(settings, ["100005"], date="2026-13-01")


def test_idempotent_rerun(settings):
    settings = sep(settings)
    first = run(settings, ["100005"])
    second = run(settings, ["100005"])
    actions = {t["action"] for t in second["results"][0]["templates"]}
    assert actions == {"UNCHANGED"}
    assert [t["sha256"] for t in first["results"][0]["templates"]] == \
           [t["sha256"] for t in second["results"][0]["templates"]]
    assert len(list(settings.output_dir.rglob("*.xlsx"))) == 2


def test_changed_master_replaces_or_conflicts(settings, workspace):
    settings = sep(settings)
    run(settings, ["100005"])
    make_master(workspace / "master" / "ATC_BCI_Ahold.xlsx", AHOLD_STORES[:2], ATC)
    resp = run(settings, ["100005"])
    ahold = next(t for t in resp["results"][0]["templates"] if t["legacy"] == "Ahold")
    assert ahold["action"] == "REPLACED" and ahold["row_count"] == 2

    strict = settings.override(output={**settings.section("output"), "on_existing": "error"})
    make_master(workspace / "master" / "ATC_BCI_Ahold.xlsx", AHOLD_STORES, ATC)
    resp = run(strict, ["100005"])
    ahold = next(t for t in resp["results"][0]["templates"] if t["legacy"] == "Ahold")
    assert ahold["status"] == "FAILED" and ahold["error"]["code"] == "TEMPLATE_EXISTS_WITH_DIFFERENT_CONTENT"


def test_storage_failure_leaves_no_partial_file(settings, monkeypatch):
    settings = sep(settings)
    def boom(self, filename):
        raise OSError("disk full")
    monkeypatch.setattr(writer.Workbook, "save", boom)
    resp = run(settings, ["100005"])
    assert resp["status"] == "FAILED"
    assert all(t["error"]["code"] == "STORAGE_ERROR" for t in resp["results"][0]["templates"])
    assert not list(settings.output_dir.rglob("*.xlsx")) and not list(settings.output_dir.rglob("*.tmp"))


def test_schema_change_in_one_master_is_isolated(settings, workspace):
    settings = sep(settings)
    wb = load_workbook(workspace / "master" / "ATC_BCI_Delhaize.xlsx")
    wb["BCI Template"]["D1"] = "Division"              # 'Division Code' header renamed
    wb.save(workspace / "master" / "ATC_BCI_Delhaize.xlsx")
    resp = run(settings, ["100005"])
    result = resp["results"][0]
    by_legacy = {t["legacy"]: t for t in result["templates"]}
    assert result["status"] == "PARTIAL_SUCCESS"
    assert by_legacy["Ahold"]["status"] == "SUCCESS"
    assert by_legacy["Delhaize"]["error"]["code"] == "SOURCE_DATA_UNAVAILABLE"


def test_missing_source_data(settings, workspace):
    for f in (workspace / "master").iterdir():
        f.unlink()
    resp = run(settings, ["100005"])
    assert resp["status"] == "FAILED"
    assert resp["results"][0]["error"]["code"] == "SOURCE_DATA_NOT_FOUND"


def test_empty_base_template(settings, workspace):
    settings = sep(settings)
    make_master(workspace / "master" / "ATC_BCI_Ahold.xlsx", [], ATC)
    resp = run(settings, ["100005"])
    ahold = next(t for t in resp["results"][0]["templates"] if t["legacy"] == "Ahold")
    assert ahold["status"] == "FAILED"


# ---------------------------------------------------------------- combined mode (default)
def test_combined_one_file_per_code(settings):
    settings = settings.override(output={"combine_legacies": True})
    resp = run(settings, ["100005", "100010"])
    assert resp["status"] == "SUCCESS"
    files = sorted(p.name for p in settings.output_dir.rglob("*.xlsx"))
    assert files == ["ATC_100005_Other_Household_Products_BCI.xlsx", "ATC_100010_BCI.xlsx"]
    t = resp["results"][1]["templates"][0]
    assert t["row_count"] == 6 and [b["legacy"] for b in t["legacies"]] == ["Ahold", "Delhaize"]
    ws = load_workbook(settings.output_dir / t["file_path"])["BCI Template"]
    locations = [ws.cell(r, 8).value for r in range(2, ws.max_row + 1)]
    assert locations == ["PDZ", "PSO", "SHA", "LRM", "HBS", "HBS"]           # Ahold rows, then Delhaize rows
    assert {ws.cell(r, 9).value for r in range(2, ws.max_row + 1)} == {100010}


def test_combined_never_written_when_a_legacy_is_missing(settings, workspace):
    settings = settings.override(output={"combine_legacies": True})
    (workspace / "master" / "ATC_BCI_Delhaize.xlsx").unlink()
    resp = run(settings, ["100005"])
    assert resp["status"] == "FAILED"
    assert resp["results"][0]["templates"][0]["error"]["code"] == "SOURCE_DATA_UNAVAILABLE"
    assert not list(settings.output_dir.rglob("*.xlsx"))


def test_combined_rerun_is_idempotent(settings):
    settings = settings.override(output={"combine_legacies": True})
    run(settings, ["100005"])
    again = run(settings, ["100005"])
    assert again["results"][0]["templates"][0]["action"] == "UNCHANGED"
