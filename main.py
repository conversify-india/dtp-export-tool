"""
DWG/PDF → Editable DTP Export Tool — FastAPI backend.
"""

from __future__ import annotations

import logging
from pathlib import Path

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, Response
from fastapi.staticfiles import StaticFiles

from converter import ConversionError, OutputFormat, is_dwg_supported, process_file
from technical_drawing import (
    TechnicalExportType,
    process_drawing_images_export,
    process_drawing_tables_export,
    process_drawing_text_export,
)

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

MAX_FILE_SIZE = 50 * 1024 * 1024  # 50 MB
ALLOWED_EXTENSIONS = {".dwg", ".dxf", ".pdf"}
STATIC_DIR = Path(__file__).parent / "static"

app = FastAPI(
    title="DWG/PDF → Editable DTP Export Tool",
    description="Convert DWG/DXF/PDF files into editable Word or PDF for translation workflows.",
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

FAVICON_PATH = STATIC_DIR / "favicon.svg"


@app.get("/favicon.ico", include_in_schema=False)
async def favicon() -> FileResponse:
    if not FAVICON_PATH.exists():
        raise HTTPException(status_code=404)
    return FileResponse(FAVICON_PATH, media_type="image/svg+xml")


@app.get("/", response_class=HTMLResponse)
async def index() -> HTMLResponse:
    index_path = STATIC_DIR / "index.html"
    if not index_path.exists():
        raise HTTPException(status_code=500, detail="Frontend not found.")
    return HTMLResponse(index_path.read_text(encoding="utf-8"))


@app.get("/health")
async def health() -> dict:
    return {
        "status": "ok",
        "dwg_supported": is_dwg_supported(),
        "supported_inputs": ["pdf", "dxf"] + (["dwg"] if is_dwg_supported() else []),
    }


@app.post("/convert")
async def convert(
    file: UploadFile = File(...),
    output_format: OutputFormat = Form("docx"),
) -> Response:
    if not file.filename:
        raise HTTPException(status_code=400, detail="No file provided.")

    ext = Path(file.filename).suffix.lower()
    if ext not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file type '{ext}'. Allowed: {', '.join(sorted(ALLOWED_EXTENSIONS))}",
        )

    content = await file.read()
    if len(content) == 0:
        raise HTTPException(status_code=400, detail="Uploaded file is empty.")
    if len(content) > MAX_FILE_SIZE:
        raise HTTPException(
            status_code=413,
            detail=f"File exceeds maximum size of {MAX_FILE_SIZE // (1024 * 1024)} MB.",
        )

    try:
        output_bytes, output_filename = process_file(file.filename, content, output_format)
    except ConversionError as exc:
        logger.warning("Conversion failed for %s: %s", file.filename, exc)
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        logger.exception("Unexpected conversion error for %s", file.filename)
        raise HTTPException(
            status_code=500,
            detail="An unexpected error occurred during conversion. Please check the file and try again.",
        ) from exc

    media_type = (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        if output_format == "docx"
        else "application/pdf"
    )

    return Response(
        content=output_bytes,
        media_type=media_type,
        headers={"Content-Disposition": f'attachment; filename="{output_filename}"'},
    )


@app.post("/convert/technical-drawing")
async def convert_technical_drawing(
    file: UploadFile = File(...),
    export_type: TechnicalExportType = Form("images"),
) -> Response:
    """Technical drawing export: images (zip), tables (xlsx), or text-only (docx)."""
    if not file.filename:
        raise HTTPException(status_code=400, detail="No file provided.")

    ext = Path(file.filename).suffix.lower()
    if ext != ".pdf":
        raise HTTPException(
            status_code=400,
            detail="Technical drawing exports accept PDF files only.",
        )

    content = await file.read()
    if len(content) == 0:
        raise HTTPException(status_code=400, detail="Uploaded file is empty.")
    if len(content) > MAX_FILE_SIZE:
        raise HTTPException(
            status_code=413,
            detail=f"File exceeds maximum size of {MAX_FILE_SIZE // (1024 * 1024)} MB.",
        )

    try:
        if export_type == "images":
            output_bytes, output_filename = process_drawing_images_export(content, file.filename)
            media_type = "application/zip"
        elif export_type == "tables":
            output_bytes, output_filename = process_drawing_tables_export(content, file.filename)
            media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        else:
            output_bytes, output_filename = process_drawing_text_export(content, file.filename)
            media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    except ConversionError as exc:
        logger.warning("Technical drawing conversion failed for %s: %s", file.filename, exc)
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        logger.exception("Unexpected technical drawing error for %s", file.filename)
        raise HTTPException(
            status_code=500,
            detail="An unexpected error occurred during technical drawing conversion.",
        ) from exc

    return Response(
        content=output_bytes,
        media_type=media_type,
        headers={"Content-Disposition": f'attachment; filename="{output_filename}"'},
    )
