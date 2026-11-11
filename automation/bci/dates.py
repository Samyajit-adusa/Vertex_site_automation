"""Document Date resolution: Current Date or Custom Date (format YYYY-MM-DD)."""
from __future__ import annotations

from datetime import date, datetime, timedelta

from .config import Settings
from .errors import RequestValidationError

CURRENT, CUSTOM = "CURRENT", "CUSTOM"


def parse_api_date(value: str, fmt: str) -> date:
    """Strict parse: the text must be a real calendar date in exactly the API format."""
    if not isinstance(value, str) or not value.strip():
        raise RequestValidationError("document_date is required when use_current_date is false",
                                     "MISSING_DOCUMENT_DATE")
    text = value.strip()
    try:
        parsed = datetime.strptime(text, fmt).date()
    except ValueError:
        raise RequestValidationError(
            f"Invalid document_date '{value}'. Expected a real date in format "
            f"{fmt.replace('%Y', 'YYYY').replace('%m', 'MM').replace('%d', 'DD')}",
            "INVALID_DOCUMENT_DATE") from None
    if parsed.strftime(fmt) != text:          # rejects '2026-9-3' style input
        raise RequestValidationError(f"Invalid document_date '{value}': use zero-padded format",
                                     "INVALID_DOCUMENT_DATE")
    return parsed


def resolve_document_date(use_current_date: bool, document_date: str | None, settings: Settings,
                          today: date | None = None) -> tuple[date, str, list[str]]:
    """Returns (document date, mode, warnings)."""
    cfg = settings.section("document_date")
    today = today or date.today()
    warnings: list[str] = []

    if use_current_date:
        if document_date:
            warnings.append(f"document_date '{document_date}' ignored because use_current_date is true")
        return today, CURRENT, warnings

    resolved = parse_api_date(document_date, cfg["api_format"])

    if resolved > today and not cfg.get("allow_future", False):
        raise RequestValidationError(f"Future document_date {resolved.isoformat()} is not allowed",
                                     "FUTURE_DOCUMENT_DATE")
    max_past = cfg.get("max_days_in_past")
    if max_past is not None and resolved < today - timedelta(days=int(max_past)):
        raise RequestValidationError(
            f"document_date {resolved.isoformat()} is more than {max_past} days in the past",
            "DOCUMENT_DATE_TOO_OLD")
    return resolved, CUSTOM, warnings
