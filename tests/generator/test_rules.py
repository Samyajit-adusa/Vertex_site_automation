from datetime import date

import pytest

from automation.bci.errors import TemplateValidationError
from automation.bci.master_data import load_masters
from automation.bci.rules import build_rows, validate_template
from automation.bci.writer import content_hash
from conftest import TODAY


def masters_by_legacy(settings):
    return {wb.legacy: wb for wb in load_masters(settings).workbooks}


def test_only_dynamic_columns_change(settings):
    ahold = masters_by_legacy(settings)["Ahold"]
    base = ahold.base_rows
    rows, _ = build_rows(ahold, "100010", TODAY, settings)

    assert list(rows.columns) == settings.section("template")["columns"]
    assert len(rows) == len(base)
    changed = [c for c in rows.columns if content_hash(rows[[c]]) != content_hash(base[[c]])]
    assert changed == ["Document Date", "Document Number", "Product Class Code"]
    assert rows["Document Number"].tolist() == ["PDZ-100010", "PSO-100010", "SHA-100010"]
    assert (rows["Product Class Code"] == 100010).all()
    assert (rows["Document Date"].dt.date == TODAY).all()
    assert rows["Division Code"].tolist() == [2000, 2000, 2030]          # combinations untouched


def test_same_code_and_date_reproduces_base(settings):
    ahold = masters_by_legacy(settings)["Ahold"]
    rows, _ = build_rows(ahold, "100005", date(2026, 9, 1), settings)
    assert content_hash(rows) == content_hash(ahold.base_rows)


def test_duplicate_document_numbers_warn_by_default(settings):
    dz = masters_by_legacy(settings)["Delhaize"]
    rows, stats = build_rows(dz, "100010", TODAY, settings)
    validate_template(rows, "100010", settings, stats)
    assert any("HBS-100010" in w for w in stats.warnings)


def test_duplicate_document_numbers_can_be_an_error(settings):
    s = settings.override(template={**settings.section("template"), "duplicate_document_numbers": "error"})
    dz = masters_by_legacy(s)["Delhaize"]
    rows, stats = build_rows(dz, "100010", TODAY, s)
    with pytest.raises(TemplateValidationError):
        validate_template(rows, "100010", s, stats)


def test_validation_catches_corruption(settings):
    ahold = masters_by_legacy(settings)["Ahold"]
    rows, stats = build_rows(ahold, "100010", TODAY, settings)
    rows.loc[0, "Division Code"] = None
    with pytest.raises(TemplateValidationError, match="blank values"):
        validate_template(rows, "100010", settings, stats)


@pytest.mark.parametrize("location", ["PDZ", "01294", "1294", "ABC12", "abc12", "12bC34"])
def test_location_code_formats_are_preserved_and_valid(settings, location):
    ahold = masters_by_legacy(settings)["Ahold"]
    ahold.base_rows.loc[0, "Destination Location Code"] = location
    rows, stats = build_rows(ahold, "100010", TODAY, settings)

    assert rows.loc[0, "Destination Location Code"] == location
    assert rows.loc[0, "Document Number"] == f"{location}-100010"
    validate_template(rows, "100010", settings, stats)


@pytest.mark.parametrize("location", ["AB-12", "AB_12"])
def test_location_code_with_punctuation_is_rejected(settings, location):
    ahold = masters_by_legacy(settings)["Ahold"]
    ahold.base_rows.loc[0, "Destination Location Code"] = location
    rows, stats = build_rows(ahold, "100010", TODAY, settings)

    with pytest.raises(TemplateValidationError, match="malformed Document Numbers"):
        validate_template(rows, "100010", settings, stats)
