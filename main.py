"""Adaptive Batch Image-to-Document Extractor: the web app and its routes."""

import asyncio
import os
from typing import Literal

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from google import genai
from google.genai import types
from pydantic import ValidationError

from extractor.config import (
    GEMINI_CONCURRENCY,
    GEMINI_TIMEOUT_SECONDS,
    MAX_BATCH_SIZE,
    MAX_FILE_SIZE_BYTES,
    logger,
)
from extractor.exporters import build_excel, build_word
from extractor.extraction import _extract_single_page, _format_gemini_error
from extractor.images import _validate_and_normalize_image
from extractor.limits import _check_rate_limit
from extractor.merging import (
    _insert_replacement,
    _merge_excel_pages,
    _merge_word_pages,
    _page_problem,
)
from extractor.schemas import MergedDocumentPayload, PageError, PageExtractionResult
from extractor.text import _sanitize_filename

app = FastAPI(title="Adaptive Batch Image-to-Document Extractor")
app.mount(
    "/static",
    StaticFiles(directory=os.path.join(os.path.dirname(__file__), "static")),
    name="static",
)


@app.get("/")
async def serve_index() -> FileResponse:
    """Serve the single-file frontend UI."""
    index_path = os.path.join(os.path.dirname(__file__), "static", "index.html")
    if not os.path.exists(index_path):
        raise HTTPException(status_code=500, detail="Frontend static/index.html not found.")
    return FileResponse(index_path)


def _require_api_key() -> str:
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        raise HTTPException(
            status_code=500,
            detail="GEMINI_API_KEY environment variable is not configured.",
        )
    return api_key


async def _read_image_upload(upload: UploadFile, filename: str) -> bytes:
    """Read an upload; raises ValueError (a failed page, not a failed batch) if too big."""
    raw = await upload.read(MAX_FILE_SIZE_BYTES + 1)
    if len(raw) > MAX_FILE_SIZE_BYTES:
        raise ValueError(f"File '{filename}' exceeds the 10 MB per-image limit.")
    return raw


# Largest request body accepted: a full batch plus the form's own overhead.
MAX_BODY_BYTES = MAX_BATCH_SIZE * MAX_FILE_SIZE_BYTES + 1024 * 1024
UPLOAD_PATHS = {"/extract", "/replace-page"}


@app.middleware("http")
async def limit_uploads(request: Request, call_next):
    """Refuse a request before its body is read, not after."""
    if request.method == "POST" and request.url.path in UPLOAD_PATHS:
        try:
            _check_rate_limit(request)
        except HTTPException as exc:
            return JSONResponse(status_code=exc.status_code, content={"detail": exc.detail})
        length = request.headers.get("content-length", "")
        if length.isdigit() and int(length) > MAX_BODY_BYTES:
            return JSONResponse(
                status_code=413,
                content={"detail": "The upload is too large (limit 150 MB per request)."},
            )
    return await call_next(request)


@app.post("/extract", response_model=MergedDocumentPayload)
async def extract_documents(
    request: Request,
    files: list[UploadFile] = File(...),
    mode: Literal["auto", "excel", "word"] = Form("auto"),
) -> MergedDocumentPayload:
    """Validate, OCR, and merge 1-15 uploaded document images."""
    api_key = _require_api_key()

    if not files or len(files) > MAX_BATCH_SIZE:
        raise HTTPException(
            status_code=400,
            detail=f"Please upload between 1 and {MAX_BATCH_SIZE} images.",
        )

    prepared_images: list[tuple[int, str, bytes]] = []
    failed_pages: list[PageError] = []

    for idx, upload in enumerate(files):
        fname = upload.filename or f"page_{idx + 1}.jpg"
        try:
            raw = await _read_image_upload(upload, fname)
            # Decoding is slow for big images: keep it off the event loop.
            normalized_bytes = await asyncio.to_thread(_validate_and_normalize_image, raw)
            prepared_images.append((idx, fname, normalized_bytes))
        except ValueError as exc:
            failed_pages.append(
                PageError(page_index=idx, filename=fname, reason=str(exc))
            )

    if not prepared_images:
        raise HTTPException(
            status_code=422,
            detail={
                "message": "All uploaded images failed validation.",
                "failed_pages": [err.model_dump() for err in failed_pages],
            },
        )

    client = genai.Client(
        api_key=api_key,
        http_options=types.HttpOptions(timeout=GEMINI_TIMEOUT_SECONDS * 1000),
    )
    semaphore = asyncio.Semaphore(GEMINI_CONCURRENCY)

    tasks = [
        _extract_single_page(client, semaphore, idx, fname, img_bytes, mode)
        for idx, fname, img_bytes in prepared_images
    ]
    results = await asyncio.gather(*tasks, return_exceptions=True)

    valid_pages: list[tuple[int, PageExtractionResult]] = []
    for (idx, fname, _), res in zip(prepared_images, results):
        if isinstance(res, Exception):
            logger.error("Page %d (%s) extraction failed: %r", idx + 1, fname, res)
            failed_pages.append(
                PageError(
                    page_index=idx,
                    filename=fname,
                    reason=_format_gemini_error(res),
                )
            )
        elif problem := _page_problem(res):
            failed_pages.append(
                PageError(page_index=idx, filename=fname, reason=problem)
            )
        else:
            valid_pages.append((idx, res))

    failed_pages.sort(key=lambda e: e.page_index)

    if not valid_pages:
        raise HTTPException(
            status_code=422,
            detail={
                "message": "No page in the batch could be extracted.",
                "failed_pages": [err.model_dump() for err in failed_pages],
            },
        )

    # Resolve output format
    if mode == "excel":
        output_format: Literal["excel", "word"] = "excel"
    elif mode == "word":
        output_format = "word"
    else:
        tabular_count = sum(1 for _, p in valid_pages if p.layout_type == "tabular")
        prose_count = len(valid_pages) - tabular_count
        output_format = "excel" if tabular_count >= prose_count else "word"

    first_filename = valid_pages[0][1].suggested_filename
    clean_slug = _sanitize_filename(first_filename)

    if output_format == "excel":
        sheets = _merge_excel_pages(valid_pages)
        return MergedDocumentPayload(
            output_format="excel",
            filename=clean_slug,
            pages_processed=len(valid_pages),
            failed_pages=failed_pages,
            sheets=sheets,
            pages=None,
        )

    pages = _merge_word_pages(valid_pages)
    return MergedDocumentPayload(
        output_format="word",
        filename=clean_slug,
        pages_processed=len(valid_pages),
        failed_pages=failed_pages,
        sheets=None,
        pages=pages,
        page_numbers=[idx + 1 for idx, _ in valid_pages],
    )


@app.post("/replace-page", response_model=MergedDocumentPayload)
async def replace_page(
    request: Request,
    file: UploadFile = File(...),
    page_index: int = Form(...),
    # Sent as a file because plain form fields are limited to 1 MB.
    document: UploadFile = File(...),
) -> MergedDocumentPayload:
    """Re-extract one failed page and return the document with it in place."""
    api_key = _require_api_key()

    try:
        current = MergedDocumentPayload.model_validate_json(await document.read())
    except ValidationError as exc:
        raise HTTPException(
            status_code=422, detail="The current document could not be read."
        ) from exc
    if all(err.page_index != page_index for err in current.failed_pages):
        raise HTTPException(
            status_code=400, detail="Only a page that failed can be replaced."
        )

    failed = f"Page {page_index + 1} could not be re-extracted."
    fname = file.filename or f"page_{page_index + 1}.jpg"
    try:
        raw = await _read_image_upload(file, fname)
        image = await asyncio.to_thread(_validate_and_normalize_image, raw)
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=f"{failed} {exc}") from exc

    try:
        page = await _extract_single_page(
            genai.Client(
        api_key=api_key,
        http_options=types.HttpOptions(timeout=GEMINI_TIMEOUT_SECONDS * 1000),
    ),
            asyncio.Semaphore(1),
            page_index,
            fname,
            image,
            current.output_format,
        )
    except Exception as exc:
        logger.error("Page %d (%s) extraction failed: %r", page_index + 1, fname, exc)
        raise HTTPException(
            status_code=422, detail=f"{failed} {_format_gemini_error(exc)}"
        ) from exc
    if problem := _page_problem(page):
        raise HTTPException(status_code=422, detail=f"{failed} {problem}")

    _insert_replacement(current, page_index, page)
    current.failed_pages = [
        err for err in current.failed_pages if err.page_index != page_index
    ]
    current.pages_processed += 1
    return current


@app.post("/export")
async def export_document(payload: MergedDocumentPayload) -> StreamingResponse:
    """Generate and stream the final .xlsx or .docx file from edited JSON."""
    clean_slug = _sanitize_filename(payload.filename)

    if payload.output_format == "excel":
        buf = await asyncio.to_thread(build_excel, payload)
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ext = "xlsx"
    else:
        buf = await asyncio.to_thread(build_word, payload)
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        ext = "docx"

    headers = {
        "Content-Disposition": f'attachment; filename="{clean_slug}.{ext}"'
    }
    return StreamingResponse(buf, media_type=media_type, headers=headers)
