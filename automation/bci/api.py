"""HTTP API for the UI.  Run:  uvicorn bci.api:app --reload"""
from __future__ import annotations

from pathlib import Path
from typing import List, Optional, Union

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse, JSONResponse
from pydantic import BaseModel, Field

from .config import load_settings
from .errors import RequestValidationError
from .logging_setup import setup_logging
from .service import BCIService, GenerationRequest

settings = load_settings()
setup_logging(settings)
service = BCIService(settings)
app = FastAPI(title="BCI Template Generation", version="1.0.0")


class GenerateBody(BaseModel):
    product_class_codes: List[Union[str, int]] = Field(..., examples=[["100005", "100006"]])
    document_date: Optional[str] = Field(None, description="YYYY-MM-DD; required when use_current_date is false",
                                         examples=["2026-09-30"])
    use_current_date: bool = False


@app.exception_handler(RequestValidationError)
def _bad_request(_, exc: RequestValidationError):
    return JSONResponse(status_code=400, content={"status": "FAILED", "error": exc.to_dict()})


@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/product-class-codes")
def product_class_codes():
    """Codes available in the ATC Matrix – use this to fill the UI selector."""
    return service.available_codes()


@app.post("/generate-bci-template")
def generate(body: GenerateBody):
    return service.generate(GenerationRequest(**body.model_dump()))


@app.get("/bci-templates/{file_path:path}")
def download(file_path: str):
    root = settings.output_dir.resolve()
    target = (root / file_path).resolve()
    if root not in target.parents or not target.is_file():      # blocks ../ traversal
        raise HTTPException(status_code=404, detail="Template not found")
    return FileResponse(target, filename=target.name,
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
