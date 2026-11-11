"""Generator CLI: python -m automation.bci.cli 100005 --current."""
from __future__ import annotations

import argparse
import json
import sys

from .config import load_settings
from .errors import RequestValidationError
from .logging_setup import setup_logging
from .service import BCIService, GenerationRequest


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Generate BCI Templates per Product Class Code")
    ap.add_argument("codes", nargs="*", help="Product Class Code(s)")
    group = ap.add_mutually_exclusive_group()
    group.add_argument("--date", help="Custom Document Date, YYYY-MM-DD")
    group.add_argument("--current", action="store_true", help="Use today's date")
    ap.add_argument("--config", help="Path to config.json")
    ap.add_argument("--list-codes", action="store_true", help="Show codes available in the ATC Matrix")
    args = ap.parse_args(argv)

    settings = load_settings(args.config)
    setup_logging(settings)
    service = BCIService(settings)
    if args.list_codes:
        print(json.dumps(service.available_codes(), indent=2))
        return 0
    try:
        response = service.generate(GenerationRequest(args.codes, args.date, args.current or not args.date))
    except RequestValidationError as err:
        print(json.dumps({"status": "FAILED", "error": err.to_dict()}, indent=2))
        return 2
    print(json.dumps(response, indent=2))
    return 0 if response["status"] == "SUCCESS" else 1


if __name__ == "__main__":
    sys.exit(main())
