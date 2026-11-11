"""Input validation for Product Class Codes."""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from .config import Settings
from .errors import CodeValidationError, RequestValidationError


@dataclass
class CodeCheck:
    valid: list[str] = field(default_factory=list)                      # unique, request order
    invalid: dict[str, CodeValidationError] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)


def normalise_code(value) -> str:
    """'100005', 100005, ' 100005 ', 100005.0 -> '100005'."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def validate_codes(raw_codes, settings: Settings) -> CodeCheck:
    cfg = settings.section("product_class_code")

    if raw_codes is None or (isinstance(raw_codes, (list, tuple)) and len(raw_codes) == 0):
        raise RequestValidationError("At least one product_class_code is required", "EMPTY_PRODUCT_CLASS_CODES")
    if isinstance(raw_codes, (str, int)):
        raw_codes = [raw_codes]
    if not isinstance(raw_codes, (list, tuple)):
        raise RequestValidationError("product_class_codes must be a list", "INVALID_REQUEST")

    limit = cfg.get("max_codes_per_request")
    if limit and len(raw_codes) > limit:
        raise RequestValidationError(f"Too many product_class_codes ({len(raw_codes)}); maximum is {limit}",
                                     "TOO_MANY_PRODUCT_CLASS_CODES")

    pattern = re.compile(cfg["pattern"])
    check = CodeCheck()
    seen: set[str] = set()
    for raw in raw_codes:
        code = normalise_code(raw)
        if not code:
            check.invalid.setdefault("", CodeValidationError("Blank Product Class Code", "MISSING_PRODUCT_CLASS_CODE"))
            continue
        if code in seen:
            check.warnings.append(f"Duplicate Product Class Code {code} ignored (processed once)")
            continue
        seen.add(code)
        if not pattern.fullmatch(code):
            check.invalid[code] = CodeValidationError(
                f"Invalid Product Class Code '{code}': must match {cfg['pattern']}", "INVALID_PRODUCT_CLASS_CODE")
        else:
            check.valid.append(code)
    if not check.valid and not check.invalid:
        raise RequestValidationError("No Product Class Codes supplied", "EMPTY_PRODUCT_CLASS_CODES")
    return check
