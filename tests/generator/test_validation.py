import pytest

from automation.bci.errors import RequestValidationError
from automation.bci.validation import validate_codes


@pytest.mark.parametrize("value", [None, []])
def test_empty_list(settings, value):
    with pytest.raises(RequestValidationError) as exc:
        validate_codes(value, settings)
    assert exc.value.code == "EMPTY_PRODUCT_CLASS_CODES"


def test_duplicates_are_processed_once(settings):
    check = validate_codes(["100005", " 100005", 100005], settings)
    assert check.valid == ["100005"] and len(check.warnings) == 2


def test_invalid_codes_do_not_block_valid_ones(settings):
    check = validate_codes(["100005", "12AB", "", "1000055"], settings)
    assert check.valid == ["100005"]
    assert set(check.invalid) == {"12AB", "", "1000055"}
    assert check.invalid[""].code == "MISSING_PRODUCT_CLASS_CODE"


def test_numbers_and_single_value_accepted(settings):
    assert validate_codes([100005, 100010.0], settings).valid == ["100005", "100010"]
    assert validate_codes("100005", settings).valid == ["100005"]


def test_too_many_codes(settings):
    s = settings.override(product_class_code={"max_codes_per_request": 2})
    with pytest.raises(RequestValidationError) as exc:
        validate_codes(["100005", "100010", "100011"], s)
    assert exc.value.code == "TOO_MANY_PRODUCT_CLASS_CODES"
