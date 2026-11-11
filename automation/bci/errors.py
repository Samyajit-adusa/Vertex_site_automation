"""Error types. Request-level errors stop the whole request (HTTP 400);
code-level errors fail one Product Class Code / one template only."""


class BCIError(Exception):
    code = "UNEXPECTED_ERROR"

    def __init__(self, message: str, code: str | None = None):
        super().__init__(message)
        self.message = message
        if code:
            self.code = code

    def to_dict(self) -> dict:
        return {"code": self.code, "message": self.message}


# ---- request level ---------------------------------------------------------
class RequestValidationError(BCIError):
    code = "INVALID_REQUEST"


# ---- product class code / template level -----------------------------------
class CodeValidationError(BCIError):
    code = "INVALID_PRODUCT_CLASS_CODE"


class SourceDataError(BCIError):
    code = "SOURCE_DATA_NOT_FOUND"


class SchemaError(BCIError):
    code = "SOURCE_SCHEMA_ERROR"


class TemplateValidationError(BCIError):
    code = "TEMPLATE_VALIDATION_FAILED"


class ExistingTemplateConflict(BCIError):
    code = "TEMPLATE_EXISTS_WITH_DIFFERENT_CONTENT"


class StorageError(BCIError):
    code = "STORAGE_ERROR"
