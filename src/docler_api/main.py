"""FastAPI server for docler document conversion library."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import anyenv
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, RedirectResponse, Response
from pydantic import TypeAdapter

from docler import __version__ as docler_version
from docler.models import PageMetadata
from docler_api import routes
from docler_api.image_to_excel import build_excel_bytes, extract_statement_from_files
from docler_api.image_to_pdf import images_to_pdf
from docler_config.chunker_configs import ChunkerConfig
from docler_config.converter_configs import ConverterConfig


STATIC_DIR = Path(__file__).resolve().parent / "static"


def _load_html(name: str) -> str:
    ui_path = STATIC_DIR / name
    if ui_path.exists():
        return ui_path.read_text(encoding="utf-8")
    alt = Path("/app/src/docler_api/static") / name
    if alt.exists():
        return alt.read_text(encoding="utf-8")
    raise FileNotFoundError(name)


app = FastAPI(
    title="Docler API",
    description="Portal e API para conversão de documentos",
    version=docler_version,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

converter_adapter = TypeAdapter[ConverterConfig](ConverterConfig)
chunker_adapter = TypeAdapter[ChunkerConfig](ChunkerConfig)


@app.get("/", response_class=HTMLResponse)
async def portal_home() -> HTMLResponse:
    """Main portal with all services."""
    try:
        return HTMLResponse(_load_html("home.html"))
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail="Portal page not found") from e


@app.get("/api")
async def api_root() -> dict[str, str]:
    """JSON API root."""
    return {
        "message": "Welcome to Docler API",
        "version": docler_version,
        "portal": "/",
        "docs": "/docs",
    }


@app.get("/ui")
async def legacy_ui() -> RedirectResponse:
    """Keep old /ui bookmark working."""
    return RedirectResponse(url="/tools/fatura-excel", status_code=307)


@app.get("/tools/fatura-excel", response_class=HTMLResponse)
async def tool_fatura_excel() -> HTMLResponse:
    try:
        return HTMLResponse(_load_html("fatura-excel.html"))
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail="Tool page not found") from e


@app.get("/tools/imagem-pdf", response_class=HTMLResponse)
async def tool_imagem_pdf() -> HTMLResponse:
    try:
        return HTMLResponse(_load_html("imagem-pdf.html"))
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail="Tool page not found") from e


@app.get("/tools/documento-texto", response_class=HTMLResponse)
async def tool_documento_texto() -> HTMLResponse:
    try:
        return HTMLResponse(_load_html("documento-texto.html"))
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail="Tool page not found") from e


@app.post("/api/image-to-excel")
async def api_image_to_excel(
    files: list[UploadFile] = File(  # noqa: B008
        ...,
        description="One or more statement images and/or PDFs (max 12 pages total)",
    ),
) -> Response:
    """Extract card statement rows from images/PDFs and return one Excel file."""
    payloads: list[tuple[bytes, str | None, str | None]] = []
    for upload in files:
        content = await upload.read()
        if content:
            payloads.append((content, upload.filename, upload.content_type))

    if not payloads:
        raise HTTPException(status_code=400, detail="Empty file")

    try:
        extract = await extract_statement_from_files(payloads)
        if not extract.rows:
            raise ValueError("No transactions found in the upload")
        excel_bytes = build_excel_bytes(extract)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e)) from e
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Failed to convert file to Excel: {e!s}",
        ) from e

    stem = Path(payloads[0][1] or "fatura").stem
    if len(payloads) > 1:
        stem = "fatura"
    filename = f"{stem}.xlsx"
    return Response(
        content=excel_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/api/image-to-pdf")
async def api_image_to_pdf(
    files: list[UploadFile] = File(..., description="One or more images"),  # noqa: B008
) -> Response:
    """Convert one or more images into a single PDF."""
    if not files:
        raise HTTPException(status_code=400, detail="At least one image is required")

    payloads: list[tuple[bytes, str | None, str | None]] = []
    for upload in files:
        content = await upload.read()
        if content:
            payloads.append((content, upload.filename, upload.content_type))

    try:
        pdf_bytes = images_to_pdf(payloads)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e)) from e
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Failed to convert images to PDF: {e!s}",
        ) from e

    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": 'attachment; filename="documento.pdf"'},
    )


@app.post("/api/convert")
async def api_convert_document(
    file: UploadFile = File(..., description="The document file to convert"),  # noqa: B008
    config: str = Form(..., description="Converter configuration JSON"),
    pdf_password: str | None = Form(None, description="Password for encrypted PDF files"),
) -> dict[str, Any]:
    """Convert a document file to markdown."""
    document = await routes.convert_document(file, config, pdf_password)
    return document.model_dump()


@app.get("/api/converters")
async def api_list_converters() -> dict[str, list[dict[str, Any]]]:
    """List all available converters."""
    return await routes.list_converters()


@app.get("/api/chunkers")
async def api_list_chunkers() -> dict[str, list[dict[str, Any]]]:
    """List all available chunkers."""
    return await routes.list_chunkers()


@app.post("/api/chunk")
async def api_chunk_document(
    file: UploadFile = File(..., description="The document file to chunk"),  # noqa: B008
    converter_config: str = Form(
        '{"type":"marker"}',
        description="Converter configuration JSON",
    ),
    chunker_config: str = Form(
        '{"type":"markdown"}',
        description="Chunker configuration JSON",
    ),
    pdf_password: str | None = Form(None, description="Password for encrypted PDF files"),
) -> dict[str, Any]:
    """Convert and chunk a document."""
    try:
        parsed_converter = converter_adapter.validate_python(
            anyenv.load_json(converter_config)
        )
        parsed_chunker = chunker_adapter.validate_python(anyenv.load_json(chunker_config))
    except (anyenv.JsonLoadError, ValueError) as e:
        raise HTTPException(status_code=400, detail=f"Invalid config JSON: {e}") from e

    chunked = await routes.chunk_document(
        file, parsed_converter, parsed_chunker, pdf_password
    )
    return chunked.model_dump()


@app.post("/api/pdf/metadata")
async def api_get_pdf_metadata(
    file: UploadFile = File(..., description="The PDF file to analyze"),  # noqa: B008
    pdf_password: str | None = Form(None, description="Password for encrypted PDF files"),
) -> PageMetadata:
    """Get PDF metadata including page count and document information."""
    return await routes.get_pdf_metadata(file, pdf_password)


@app.get("/health")
async def health_check() -> dict[str, str]:
    """Health check endpoint."""
    return {"status": "ok"}


@app.get("/ready")
async def readiness_check() -> dict[str, str]:
    """Readiness check endpoint."""
    return {"status": "ready"}


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=8000)
