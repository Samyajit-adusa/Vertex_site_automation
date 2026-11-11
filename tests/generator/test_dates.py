from datetime import date

import pytest

from automation.bci.dates import CURRENT, CUSTOM, resolve_document_date
from automation.bci.errors import RequestValidationError
from conftest import TODAY


def test_current_date(settings):
    d, mode, warnings = resolve_document_date(True, None, settings, TODAY)
    assert d == TODAY and mode == CURRENT and warnings == []


def test_current_date_ignores_custom_with_warning(settings):
    d, _, warnings = resolve_document_date(True, "2026-01-01", settings, TODAY)
    assert d == TODAY and warnings


def test_custom_date(settings):
    d, mode, _ = resolve_document_date(False, "2026-09-01", settings, TODAY)
    assert d == date(2026, 9, 1) and mode == CUSTOM


@pytest.mark.parametrize("value, code", [
    (None, "MISSING_DOCUMENT_DATE"), ("", "MISSING_DOCUMENT_DATE"),
    ("30-09-2026", "INVALID_DOCUMENT_DATE"), ("2026/09/30", "INVALID_DOCUMENT_DATE"),
    ("2026-02-30", "INVALID_DOCUMENT_DATE"), ("2026-9-1", "INVALID_DOCUMENT_DATE"),
    ("hello", "INVALID_DOCUMENT_DATE"),
])
def test_invalid_custom_dates(settings, value, code):
    with pytest.raises(RequestValidationError) as exc:
        resolve_document_date(False, value, settings, TODAY)
    assert exc.value.code == code


def test_future_date_blocked_by_default(settings):
    with pytest.raises(RequestValidationError) as exc:
        resolve_document_date(False, "2026-10-01", settings, TODAY)
    assert exc.value.code == "FUTURE_DOCUMENT_DATE"


def test_future_date_allowed_by_config(settings):
    s = settings.override(document_date={"allow_future": True})
    assert resolve_document_date(False, "2026-10-01", s, TODAY)[0] == date(2026, 10, 1)


def test_max_days_in_past(settings):
    s = settings.override(document_date={"max_days_in_past": 30})
    with pytest.raises(RequestValidationError) as exc:
        resolve_document_date(False, "2026-01-01", s, TODAY)
    assert exc.value.code == "DOCUMENT_DATE_TOO_OLD"
