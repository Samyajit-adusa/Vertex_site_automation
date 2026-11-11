"""Orchestration: validate -> resolve date -> per code: copy approved template -> set E/I -> validate -> write.

UI-independent. The API (api.py) and the command line (cli.py) are thin wrappers around
BCIService.generate().
"""
from __future__ import annotations

import logging
import uuid
from dataclasses import dataclass
from datetime import date
from pathlib import Path

from .config import Settings, load_settings
from .dates import resolve_document_date
from .errors import BCIError, SourceDataError
from .master_data import MasterData, load_masters
import pandas as pd

from .rules import BuildStats, build_rows, validate_template
from .validation import validate_codes
from .writer import output_path, write_template

log = logging.getLogger("bci.service")

SUCCESS, PARTIAL, FAILED = "SUCCESS", "PARTIAL_SUCCESS", "FAILED"


@dataclass
class GenerationRequest:
    product_class_codes: list
    document_date: str | None = None
    use_current_date: bool = False

    @classmethod
    def from_dict(cls, payload: dict) -> "GenerationRequest":
        return cls(product_class_codes=payload.get("product_class_codes"),
                   document_date=payload.get("document_date"),
                   use_current_date=bool(payload.get("use_current_date", False)))


def overall_status(statuses: list[str]) -> str:
    if statuses and all(s == SUCCESS for s in statuses):
        return SUCCESS
    if any(s in (SUCCESS, PARTIAL) for s in statuses):
        return PARTIAL
    return FAILED


class BCIService:
    def __init__(self, settings: Settings | None = None):
        self.settings = settings or load_settings()

    # ------------------------------------------------------------------ #
    def available_codes(self) -> dict:
        masters = load_masters(self.settings)
        return {"product_class_codes": [{"code": c, "description": d} for c, d in sorted(masters.atc_catalog.items())],
                "code_pattern": self.settings.section("product_class_code")["pattern"],
                "legacies": [{"legacy": wb.legacy, "rows": len(wb.base_rows), "base_product_class_code": wb.base_code}
                             for wb in masters.workbooks],
                "master_errors": masters.errors}

    # ------------------------------------------------------------------ #
    def generate(self, request: GenerationRequest | dict, today: date | None = None) -> dict:
        """Raises RequestValidationError for request-level problems (-> HTTP 400).
        Everything else is reported per Product Class Code in the response."""
        if isinstance(request, dict):
            request = GenerationRequest.from_dict(request)
        request_id = uuid.uuid4().hex[:12]

        codes = validate_codes(request.product_class_codes, self.settings)
        doc_date, mode, date_warnings = resolve_document_date(
            request.use_current_date, request.document_date, self.settings, today)
        log.info("[%s] request: codes=%s date=%s (%s)", request_id,
                 codes.valid + list(codes.invalid), doc_date, mode)

        masters = load_masters(self.settings)
        results = []
        for bad_code, err in codes.invalid.items():
            log.warning("[%s] PCC %s rejected: %s", request_id, bad_code or "(blank)", err.message)
            results.append(self._failed(bad_code, doc_date, err))
        for code in codes.valid:
            results.append(self._generate_code(code, doc_date, masters, request_id))

        order = {c: i for i, c in enumerate(codes.valid + list(codes.invalid))}
        results.sort(key=lambda r: order.get(r["product_class_code"], 0))
        response = {
            "request_id": request_id,
            "document_date": doc_date.isoformat(),
            "date_mode": mode,
            "status": overall_status([r["status"] for r in results]),
            "warnings": codes.warnings + date_warnings,
            "results": results,
        }
        log.info("[%s] finished: %s", request_id, response["status"])
        return response

    # ------------------------------------------------------------------ #
    def _generate_code(self, code: str, doc_date: date, masters: MasterData, request_id: str) -> dict:
        tag = f"[{request_id}] PCC {code}"
        try:
            if not masters.workbooks:
                raise SourceDataError("No usable master workbooks: " + "; ".join(
                    f"{k}: {v}" for k, v in masters.errors.items()))
            catalog = masters.atc_catalog
            require = self.settings.section("product_class_code").get("require_in_atc_matrix", False)
            if require and code not in catalog:
                raise BCIError(f"Product Class Code {code} is not in the ATC Matrix", "PRODUCT_CLASS_CODE_NOT_FOUND")
        except BCIError as err:
            log.error("%s failed: %s", tag, err.message)
            return self._failed(code, doc_date, err)

        description = catalog.get(code, "")
        templates, warnings = [], []
        if self.settings.section("output").get("combine_legacies", True):
            templates.append(self._generate_combined(code, description, doc_date, masters, tag, warnings))
            return self._code_result(code, description, doc_date, templates, warnings, tag)

        for legacy, message in masters.errors.items():
            templates.append({"legacy": legacy, "status": FAILED,
                              "error": {"code": "SOURCE_DATA_UNAVAILABLE", "message": message}})

        for wb in masters.workbooks:
            templates.append(self._generate_template(code, description, doc_date, wb, tag, warnings))
        return self._code_result(code, description, doc_date, templates, warnings, tag)

    def _code_result(self, code, description, doc_date, templates, warnings, tag) -> dict:
        status = overall_status([t["status"] for t in templates])
        result = {"product_class_code": code, "description": description, "document_date": doc_date.isoformat(),
                  "status": status, "templates": templates, "warnings": warnings}
        if status == FAILED:
            result["error"] = {"code": "ALL_TEMPLATES_FAILED",
                               "message": "; ".join(t["error"]["message"] for t in templates if t.get("error"))}
        log.info("%s -> %s", tag, status)
        return result

    def _generate_combined(self, code, description, doc_date, masters: MasterData, tag, warnings) -> dict:
        """ONE file per Product Class Code: the approved templates of all legacies, one after the other.
        Every legacy must be available – an incomplete file is never written."""
        legacies = self.settings.raw.get("legacies", [])
        label = " + ".join(legacies)
        try:
            loaded = {wb.legacy: wb for wb in masters.workbooks}
            missing = [l for l in legacies if l not in loaded]
            if missing:
                detail = "; ".join(f"{k}: {v}" for k, v in masters.errors.items())
                raise SourceDataError(f"Master data not available for {missing}. {detail}".strip(),
                                      "SOURCE_DATA_UNAVAILABLE")

            parts, breakdown, doc_numbers = [], [], {}
            doc_col = self.settings.section("template")["derived_columns"]["document_number"]
            for legacy in legacies:
                wb = loaded[legacy]
                rows, stats = build_rows(wb, code, doc_date, self.settings)
                validate_template(rows, code, self.settings, stats)
                warnings.extend(f"{legacy}: {w}" for w in stats.warnings)
                parts.append(rows)
                doc_numbers[legacy] = set(rows[doc_col])
                breakdown.append({"legacy": legacy, "row_count": len(rows),
                                  "base_product_class_code": wb.base_code, "source_file": wb.path.name})

            combined = pd.concat(parts, ignore_index=True)
            validate_template(combined, code, self.settings, BuildStats())      # same checks on the whole file
            for i, a in enumerate(legacies):
                for b in legacies[i + 1:]:
                    overlap = sorted(doc_numbers[a] & doc_numbers[b])
                    if overlap:
                        warnings.append(f"Document Numbers in both {a} and {b}: {overlap[:10]}")

            path = output_path(self.settings, code, description, "", doc_date, "file_name_combined")
            action, sha = write_template(combined, path, self.settings)
            log.info("%s: %s %s (%d rows: %s)", tag, action, path.name, len(combined),
                     ", ".join(f"{b['legacy']} {b['row_count']}" for b in breakdown))
            return {"legacy": label, "status": SUCCESS, "action": action, "file_name": path.name,
                    "file_path": str(path.relative_to(self.settings.output_dir)).replace("\\", "/"),
                    "row_count": len(combined), "legacies": breakdown, "sha256": sha}
        except BCIError as err:
            log.error("%s failed: %s", tag, err.message)
            return {"legacy": label, "status": FAILED, "error": err.to_dict()}
        except Exception as err:
            log.exception("%s unexpected error", tag)
            return {"legacy": label, "status": FAILED, "error": {"code": "UNEXPECTED_ERROR", "message": str(err)}}

    def _generate_template(self, code, description, doc_date, wb, tag, warnings) -> dict:
        path: Path | None = None
        try:
            rows, stats = build_rows(wb, code, doc_date, self.settings)
            validate_template(rows, code, self.settings, stats)
            path = output_path(self.settings, code, description, wb.legacy, doc_date)
            action, sha = write_template(rows, path, self.settings)
            warnings.extend(f"{wb.legacy}: {w}" for w in stats.warnings)
            log.info("%s %s: %s %s (%d rows, copied from base code %s)", tag, wb.legacy,
                     action, path.name, len(rows), wb.base_code or "-")
            return {"legacy": wb.legacy, "status": SUCCESS, "action": action,
                    "file_name": path.name,
                    "file_path": str(path.relative_to(self.settings.output_dir)).replace("\\", "/"),
                    "row_count": len(rows), "base_product_class_code": wb.base_code, "sha256": sha}
        except BCIError as err:
            log.error("%s %s failed: %s", tag, wb.legacy, err.message)
            return {"legacy": wb.legacy, "status": FAILED, "error": err.to_dict()}
        except Exception as err:                      # unexpected: never break the other codes
            log.exception("%s %s unexpected error", tag, wb.legacy)
            return {"legacy": wb.legacy, "status": FAILED,
                    "error": {"code": "UNEXPECTED_ERROR", "message": str(err)}}

    @staticmethod
    def _failed(code: str, doc_date: date, err: BCIError) -> dict:
        return {"product_class_code": code, "document_date": doc_date.isoformat(), "status": FAILED,
                "templates": [], "warnings": [], "error": err.to_dict()}
