"""Reading one page with Gemini: prompt, retries and error messages."""

import asyncio
from typing import Any, Literal

from google import genai
from google.genai import types
from pydantic import ValidationError

from extractor.config import GEMINI_MODEL, RETRY_DELAYS, logger
from extractor.schemas import PageExtractionResult


def _build_extraction_prompt(mode: Literal["auto", "excel", "word"]) -> str:
    base = (
        "You are an expert document OCR and layout-extraction engine. "
        "Transcribe ALL visible text accurately—including handwriting, faded ink, "
        "and low-light or slightly skewed photos—without inventing or skipping content. "
        "Copy every number exactly as written, keeping its separators, brackets, signs and "
        "currency marks. "
        "If the image is too blurry, dark or cut off to read reliably, set `is_readable` to false, "
        "give a short `unreadable_reason` and leave the content fields empty; never guess. "
        "If only some words are illegible, transcribe the rest and write [illegible] in their place. "
        "Provide a short, clean snake_case `suggested_filename` (no extension) describing the document.\n\n"
    )
    table_rules = (
        "`headers` holds the column headings printed on the page and `rows` holds the records, "
        "every row with the same number of cells and \"\" for a blank cell. "
        "If the page has no column headings (for example a continuation page), leave `headers` "
        "empty; do not invent headings. "
        "Put all text outside the table (titles, names, addresses, dates, reference numbers, "
        "remarks, signatures) in `notes`, one item per line of text, top to bottom."
    )
    if mode == "excel":
        return base + (
            "MODE: EXCEL (TABULAR). Set `layout_type` to \"tabular\". "
            f"{table_rules} Leave `blocks` empty."
        )
    if mode == "word":
        return base + (
            "MODE: WORD (PROSE). Set `layout_type` to \"prose\". "
            "Extract the document into `blocks` in top-to-bottom reading order:\n"
            "- Use kind=\"single\" for standard paragraphs, centered titles/letterheads, "
            "right-aligned dates/addresses/signatures, with accurate `alignment` (\"left\", \"center\", \"right\") "
            "and `is_bold`.\n"
            "- Use kind=\"split_row\" when a single horizontal line has distinct text on the far left "
            "and far right (e.g., reference number on left, date on right), populating `left_text` and `right_text`.\n"
            "- Use kind=\"table\" for any embedded table, populating `table_headers` and `table_rows`.\n"
            "Leave top-level `headers`, `rows` and `notes` empty."
        )
    return base + (
        "MODE: AUTO-DETECT.\n"
        "- If the image is primarily a table, ledger, receipt, invoice line-item sheet, inventory list, "
        "or attendance log, set `layout_type` to \"tabular\". "
        f"{table_rules} Leave `blocks` empty.\n"
        "- If the image is a letter, memo, notice, report, or prose document (even if it contains an embedded table), "
        "set `layout_type` to \"prose\" and populate `blocks`:\n"
        "  * kind=\"single\": `text`, `alignment` (\"left\" | \"center\" | \"right\"), `is_bold`.\n"
        "  * kind=\"split_row\": `left_text`, `right_text` when one horizontal line has distinct left and right text.\n"
        "  * kind=\"table\": `table_headers`, `table_rows` for embedded tables.\n"
        "  Leave top-level `headers`, `rows` and `notes` empty."
    )


def _format_gemini_error(exc: Exception) -> str:
    """Extract a concise, user-friendly error message from Gemini SDK exceptions."""
    msg = getattr(exc, "message", None) or str(exc)
    code = getattr(exc, "code", None)
    upper = msg.upper()
    if code in (401, 403) or "API_KEY" in upper or "PERMISSION_DENIED" in upper:
        return "Invalid or unauthorized Gemini API key. Check GEMINI_API_KEY in .env."
    if code == 429 or "RESOURCE_EXHAUSTED" in upper or "QUOTA" in upper:
        return "Gemini API rate limit or quota exceeded. Please wait a moment and retry."
    if code == 404 or "NOT_FOUND" in upper:
        return f"Gemini model '{GEMINI_MODEL}' is unavailable: {msg}"
    return msg[:240] if len(msg) > 240 else msg


def _is_temporary(exc: Exception) -> bool:
    """True for errors that usually clear up: busy servers and timeouts."""
    if getattr(exc, "code", None) in (429, 500, 502, 503, 504):
        return True
    return "timeout" in type(exc).__name__.lower() or "timed out" in str(exc).lower()


async def _extract_single_page(
    client: genai.Client,
    semaphore: asyncio.Semaphore,
    page_index: int,
    filename: str,
    image_bytes: bytes,
    mode: Literal["auto", "excel", "word"],
) -> PageExtractionResult:
    prompt = _build_extraction_prompt(mode)
    for attempt in range(len(RETRY_DELAYS) + 1):
        try:
            async with semaphore:
                response = await client.aio.models.generate_content(
                    model=GEMINI_MODEL,
                    contents=[
                        types.Part.from_bytes(data=image_bytes, mime_type="image/jpeg"),
                        prompt,
                    ],
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=PageExtractionResult,
                    ),
                )
            break
        except Exception as exc:
            if attempt == len(RETRY_DELAYS) or not _is_temporary(exc):
                raise
            logger.warning("Page %d: temporary error %r, retrying", page_index + 1, exc)
            await asyncio.sleep(RETRY_DELAYS[attempt])

    return _read_response(response, page_index, filename)


def _read_response(response: Any, page_index: int, filename: str) -> PageExtractionResult:
    for candidate in getattr(response, "candidates", None) or []:
        reason = str(getattr(candidate, "finish_reason", "") or "").upper()
        if "MAX_TOKENS" in reason:
            raise ValueError(
                "The page has too much text for one reply, so the answer was cut off."
            )
    if response.parsed is not None and isinstance(response.parsed, PageExtractionResult):
        return response.parsed
    if response.text:
        try:
            return PageExtractionResult.model_validate_json(response.text)
        except ValidationError as exc:
            raise ValueError(
                "The model's reply could not be read (it may have been cut off). Try again."
            ) from exc
    raise ValueError(f"Empty response from Gemini for page {page_index + 1} ({filename}).")
