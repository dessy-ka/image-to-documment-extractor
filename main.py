"""Adaptive Batch Image-to-Document Extractor backend."""

import asyncio
from collections import defaultdict
import io
import logging
import os
import re
import time
from typing import Any, Literal, Optional

from dotenv import load_dotenv
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from google import genai
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, ImageOps, UnidentifiedImageError
from pydantic import BaseModel, Field

load_dotenv(override=True)
logger = logging.getLogger("uvicorn.error")

MAX_BATCH_SIZE = 15
MAX_FILE_SIZE_BYTES = 10 * 1024 * 1024  # 10 MB per image
RATE_LIMIT_REQUESTS = 15
RATE_LIMIT_WINDOW_SECONDS = 60
GEMINI_CONCURRENCY = 5
GEMINI_MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.8-flash")

# Guard against decompression bombs in Pillow
Image.MAX_IMAGE_PIXELS = 40_000_000

app = FastAPI(title="Adaptive Batch Image-to-Document Extractor")
app.mount(
    "/static",
    StaticFiles(directory=os.path.join(os.path.dirname(__file__), "static")),
    name="static",
)

_rate_limit_store: dict[str, list[float]] = defaultdict(list)

CURRENCY = r"(?:GH₵|GH¢|GHS|₵|\$|€|£)"
CURRENCY_PREFIX_RE = re.compile(rf"^{CURRENCY}\s*", flags=re.IGNORECASE)
CURRENCY_SUFFIX_RE = re.compile(rf"\s*{CURRENCY}$", flags=re.IGNORECASE)
# Digits, optionally grouped in threes by commas, with "." as the decimal mark.
PLAIN_NUMBER_RE = re.compile(
    r"(?:(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.[0-9]+)?|\.[0-9]+)"
)
MAX_SIGNIFICANT_DIGITS = 15  # Excel cannot hold more without rounding
MAX_BARE_INTEGER_DIGITS = 11  # longer ones are almost always identifiers
MAX_DECIMAL_PLACES = 30
NOTES_SHEET_NAME = "Page_Notes"
NOTES_HEADERS = ["Page", "Text"]
INVALID_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]]")
SLUG_UNSAFE_RE = re.compile(r"[^a-zA-Z0-9_-]+")


# ---------------------------------------------------------------------------
# Pydantic Schemas
# ---------------------------------------------------------------------------


class ProseBlock(BaseModel):
    """Represents a single logical block in a prose/letter/mixed document."""

    kind: Literal["single", "split_row", "table"]
    text: str = ""
    alignment: Literal["left", "center", "right"] = "left"
    is_bold: bool = False
    left_text: str = ""
    right_text: str = ""
    table_headers: list[str] = Field(default_factory=list)
    table_rows: list[list[str]] = Field(default_factory=list)


class PageExtractionResult(BaseModel):
    """Structured per-page output schema returned by Gemini Vision OCR."""

    layout_type: Literal["tabular", "prose"]
    is_readable: bool = True
    unreadable_reason: str = ""
    suggested_filename: str = "extracted_document"
    headers: list[str] = Field(default_factory=list)
    rows: list[list[str]] = Field(default_factory=list)
    blocks: list[ProseBlock] = Field(default_factory=list)
    notes: list[str] = Field(default_factory=list)


class ExcelSheetPayload(BaseModel):
    """Represents one worksheet in an Excel export."""

    sheet_name: str
    headers: list[str]
    rows: list[list[str]]


class PageError(BaseModel):
    """Describes a per-page extraction or validation failure."""

    page_index: int
    filename: str
    reason: str


class MergedDocumentPayload(BaseModel):
    """Merged document payload returned by /extract and accepted by /export."""

    output_format: Literal["excel", "word"]
    filename: str
    pages_processed: int
    failed_pages: list[PageError] = Field(default_factory=list)
    sheets: Optional[list[ExcelSheetPayload]] = None
    pages: Optional[list[list[ProseBlock]]] = None


# ---------------------------------------------------------------------------
# Helpers: Rate Limiting, Sanitization, & Image Pre-Processing
# ---------------------------------------------------------------------------


def _get_client_ip(request: Request) -> str:
    forwarded = request.headers.get("x-forwarded-for")
    if forwarded:
        return forwarded.split(",")[0].strip()
    return request.client.host if request.client else "unknown"


def _check_rate_limit(request: Request) -> None:
    ip = _get_client_ip(request)
    now = time.monotonic()
    cutoff = now - RATE_LIMIT_WINDOW_SECONDS
    recent = [ts for ts in _rate_limit_store[ip] if ts > cutoff]
    if len(recent) >= RATE_LIMIT_REQUESTS:
        _rate_limit_store[ip] = recent
        raise HTTPException(
            status_code=429,
            detail=(
                f"Rate limit exceeded ({RATE_LIMIT_REQUESTS} requests per "
                f"{RATE_LIMIT_WINDOW_SECONDS}s). Please wait and try again."
            ),
        )
    recent.append(now)
    _rate_limit_store[ip] = recent


def _sanitize_filename(name: str, fallback: str = "extracted_document") -> str:
    cleaned = SLUG_UNSAFE_RE.sub("_", name.strip()).strip("_-")
    return cleaned[:80] if cleaned else fallback


def _validate_and_normalize_image(raw_bytes: bytes) -> bytes:
    """Verify image magic bytes via Pillow, fix EXIF orientation, and return JPEG bytes."""
    if not raw_bytes:
        raise ValueError("Uploaded file is empty.")

    try:
        with Image.open(io.BytesIO(raw_bytes)) as img_check:
            img_check.verify()
    except (UnidentifiedImageError, OSError, ValueError) as exc:
        raise ValueError("File is not a valid or supported image.") from exc

    try:
        with Image.open(io.BytesIO(raw_bytes)) as img:
            transposed = ImageOps.exif_transpose(img)
            if transposed.mode in ("RGBA", "LA", "P"):
                rgba = transposed.convert("RGBA")
                background = Image.new("RGB", rgba.size, (255, 255, 255))
                background.paste(rgba, mask=rgba.split()[3])
                rgb = background
            elif transposed.mode != "RGB":
                rgb = transposed.convert("RGB")
            else:
                rgb = transposed

            out_buf = io.BytesIO()
            rgb.save(out_buf, format="JPEG", quality=90)
            return out_buf.getvalue()
    except (OSError, ValueError) as exc:
        raise ValueError(f"Failed to decode or normalize image: {exc}") from exc


# ---------------------------------------------------------------------------
# Helpers: Gemini Vision Extraction
# ---------------------------------------------------------------------------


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


async def _extract_single_page(
    client: genai.Client,
    semaphore: asyncio.Semaphore,
    page_index: int,
    filename: str,
    image_bytes: bytes,
    mode: Literal["auto", "excel", "word"],
) -> PageExtractionResult:
    prompt = _build_extraction_prompt(mode)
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
                temperature=0.1,
            ),
        )

    if response.parsed is not None and isinstance(response.parsed, PageExtractionResult):
        return response.parsed
    if response.text:
        return PageExtractionResult.model_validate_json(response.text)
    raise ValueError(f"Empty response from Gemini for page {page_index + 1} ({filename}).")


# ---------------------------------------------------------------------------
# Helpers: Batch Merging
# ---------------------------------------------------------------------------


def _has_text(cells: list[str]) -> bool:
    return any(cell.strip() for cell in cells)


def _has_table(page: PageExtractionResult) -> bool:
    return _has_text(page.headers) or any(_has_text(row) for row in page.rows)


def _page_problem(page: PageExtractionResult) -> Optional[str]:
    """Say why a page produced nothing usable, or return None if it did."""
    if not page.is_readable:
        reason = page.unreadable_reason.strip().rstrip(".")[:200]
        if reason:
            return f"The page could not be read: {reason}."
        return "The page could not be read."

    found = _has_table(page) or _has_text(page.notes)
    for block in page.blocks:
        found = (
            found
            or _has_text([block.text, block.left_text, block.right_text, *block.table_headers])
            or any(_has_text(row) for row in block.table_rows)
        )
    return None if found else "No text was found on this page."


def _used_width(row: list[str]) -> int:
    """Length of a row, ignoring blank cells at its end."""
    width = len(row)
    while width and not row[width - 1].strip():
        width -= 1
    return width


def _fit_row(row: list[str], width: int) -> list[str]:
    """Pad or trim a row to `width`. Callers choose a width that keeps all text."""
    return (list(row) + [""] * width)[:width]


def _fit_table(
    headers: list[str], rows: list[list[str]]
) -> tuple[list[str], list[list[str]]]:
    """Give headings and rows one width without discarding any cell text.

    A row with text beyond the last heading adds `Column_N` headings.
    """
    if headers:
        width = max([len(headers), *(_used_width(row) for row in rows)])
    else:
        width = max([1, *(len(row) for row in rows)])
    names = list(headers) + [f"Column_{i + 1}" for i in range(len(headers), width)]
    return names, [_fit_row(row, width) for row in rows]


def _headers_match(h1: list[str], h2: list[str]) -> bool:
    return [c.strip().lower() for c in h1] == [c.strip().lower() for c in h2]


def _drop_repeated_header(
    headings: list[str], rows: list[list[str]]
) -> list[list[str]]:
    """Remove a first row that only repeats the column headings."""
    if (
        rows
        and _used_width(rows[0]) <= len(headings)
        and _headers_match(headings, _fit_row(rows[0], len(headings)))
    ):
        return rows[1:]
    return rows


def _append_rows(
    sheet: ExcelSheetPayload, headers: list[str], rows: list[list[str]]
) -> None:
    """Add rows to a sheet, widening whichever side is narrower."""
    sheet.headers = sheet.headers + headers[len(sheet.headers):]
    width = len(sheet.headers)
    sheet.rows = [_fit_row(row, width) for row in [*sheet.rows, *rows]]


def _remove_repeated_table(page: PageExtractionResult) -> PageExtractionResult:
    """Drop one copy when a page returns the same table in both places."""
    if not _has_table(page):
        return page
    for i, block in enumerate(page.blocks):
        if (
            block.kind == "table"
            and block.table_headers == page.headers
            and block.table_rows == page.rows
        ):
            if page.layout_type == "tabular":
                return page.model_copy(
                    update={"blocks": page.blocks[:i] + page.blocks[i + 1:]}
                )
            return page.model_copy(update={"headers": [], "rows": []})
    return page


def _repair_blocks(blocks: list[ProseBlock]) -> list[ProseBlock]:
    """Relabel blocks whose only text sits in the fields of another kind."""
    repaired: list[ProseBlock] = []
    for block in blocks:
        filled = {
            "single": _has_text([block.text]),
            "split_row": _has_text([block.left_text, block.right_text]),
            "table": _has_text(block.table_headers)
            or any(_has_text(row) for row in block.table_rows),
        }
        if filled[block.kind] or not any(filled.values()):
            repaired.append(block)
        else:
            repaired.extend(
                block.model_copy(update={"kind": kind})
                for kind, has_content in filled.items()
                if has_content
            )
    return repaired


def _prose_to_sheets(
    blocks: list[ProseBlock], page_num: int
) -> list[tuple[ExcelSheetPayload, list[str], bool]]:
    """Convert a prose page into one or more Excel sheets without losing content.

    Each result is (sheet, headings, is_table). `headings` are the ones used to
    match other tables, and are empty for a table printed without any.
    """
    results: list[tuple[ExcelSheetPayload, list[str], bool]] = []
    text_rows: list[list[str]] = []

    for block in blocks:
        if block.kind == "table" and (block.table_headers or block.table_rows):
            headings = block.table_headers if _has_text(block.table_headers) else []
            headers, rows = _fit_table(headings, block.table_rows)
            suffix = f"_{len(results) + 1}" if results else ""
            sheet = ExcelSheetPayload(
                sheet_name=f"Page_{page_num}{suffix}",
                headers=headers,
                rows=rows,
            )
            results.append((sheet, headings, True))
        elif block.kind == "split_row":
            if block.left_text or block.right_text:
                text_rows.append([block.left_text, block.right_text])
        elif block.kind == "single" and block.text.strip():
            text_rows.append([block.text.strip(), ""])

    if text_rows:
        headings = ["Content", "Secondary"]
        sheet = ExcelSheetPayload(
            sheet_name=f"Page_{page_num}_Text",
            headers=headings,
            rows=text_rows,
        )
        results.append((sheet, headings, False))
    return results


def _continuation_width(
    rows: list[list[str]], headings: list[str], sheet: ExcelSheetPayload
) -> Optional[int]:
    """Column count under which unheaded rows continue a table, if any.

    Blank cells at the end of a row may or may not count as columns.
    """
    used = max(_used_width(row) for row in rows)
    given = max(len(row) for row in rows)
    for width in (len(headings), len(sheet.headers)):
        if width and used <= width <= given:
            return width
    return None


def _merge_excel_pages(
    valid_pages: list[tuple[int, PageExtractionResult]],
) -> list[ExcelSheetPayload]:
    sheets: list[ExcelSheetPayload] = []
    primary_headings: list[str] = []  # printed headings of the first sheet
    # The latest table in reading order, with its printed headings.
    last_table: Optional[tuple[ExcelSheetPayload, list[str]]] = None
    note_rows: list[list[str]] = []

    for idx, raw_page in valid_pages:
        # Read whatever the page holds, even if it disagrees with `layout_type`.
        page = _remove_repeated_table(raw_page)
        note_rows.extend(
            [str(idx + 1), note.strip()] for note in page.notes if note.strip()
        )

        if _has_table(page):
            headings = page.headers if _has_text(page.headers) else []
            width = None
            if not headings and last_table is not None:
                width = _continuation_width(page.rows, last_table[1], last_table[0])

            if width is not None:
                # No headings and the same column count: a continuation page.
                target, base = last_table
                rows = [_fit_row(row, width) for row in page.rows]
                if base:
                    rows = _drop_repeated_header(base, rows)
                _append_rows(target, [], rows)
            else:
                headers, rows = _fit_table(headings, page.rows)
                if sheets and headings and _headers_match(primary_headings, headings):
                    target = sheets[0]
                    _append_rows(target, headers, _drop_repeated_header(headings, rows))
                else:
                    target = ExcelSheetPayload(
                        sheet_name=f"Page_{idx + 1}" if sheets else "Extracted_Records",
                        headers=headers,
                        rows=rows,
                    )
                    if not sheets:
                        primary_headings = headings
                    sheets.append(target)
                last_table = (target, headings)

        for sheet, headings, is_table in _prose_to_sheets(
            _repair_blocks(page.blocks), idx + 1
        ):
            if sheets and headings and _headers_match(primary_headings, headings):
                target = sheets[0]
                _append_rows(
                    target,
                    sheet.headers,
                    _drop_repeated_header(headings, sheet.rows),
                )
            else:
                if not sheets:
                    primary_headings = headings
                    sheet.sheet_name = "Extracted_Records"
                target = sheet
                sheets.append(target)
            if is_table:
                last_table = (target, headings)

    if note_rows:
        sheets.append(
            ExcelSheetPayload(
                sheet_name=NOTES_SHEET_NAME,
                headers=list(NOTES_HEADERS),
                rows=note_rows,
            )
        )

    if not sheets:
        sheets.append(
            ExcelSheetPayload(
                sheet_name="Extracted_Records",
                headers=["Column_1"],
                rows=[],
            )
        )

    used_names: set[str] = set()
    for sheet in sheets:
        sheet.sheet_name = _sanitize_sheet_name(sheet.sheet_name, used_names)
    return sheets


def _merge_word_pages(
    valid_pages: list[tuple[int, PageExtractionResult]],
) -> list[list[ProseBlock]]:
    pages: list[list[ProseBlock]] = []
    for _, raw_page in valid_pages:
        page = _remove_repeated_table(raw_page)
        blocks = [
            ProseBlock(kind="single", text=note.strip())
            for note in page.notes
            if note.strip()
        ]
        if _has_table(page):
            blocks.append(
                ProseBlock(
                    kind="table",
                    table_headers=page.headers,
                    table_rows=page.rows,
                )
            )
        blocks.extend(_repair_blocks(page.blocks))
        pages.append(blocks or [ProseBlock(kind="single", text="")])
    return pages


# ---------------------------------------------------------------------------
# Helpers: Excel & Word File Generators (Strictly In-Memory)
# ---------------------------------------------------------------------------


def _sanitize_sheet_name(name: str, existing: set[str]) -> str:
    cleaned = INVALID_SHEET_CHARS_RE.sub("_", name.strip()) or "Sheet"
    base = cleaned[:31]
    candidate = base
    counter = 2
    while candidate in existing:
        suffix = f"_{counter}"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        counter += 1
    existing.add(candidate)
    return candidate


def _parse_numeric_cell(raw: str) -> tuple[Any, Optional[str]]:
    """Convert a cell to a number only when its meaning is clear.

    Returns (value, number_format). Anything doubtful comes back unchanged as
    text, because converting it could alter what the page said.
    """
    text = raw.strip()
    if not text:
        return "", None
    unchanged = (raw, None)

    body, currency_marks = text, 0

    def strip_currency() -> None:
        nonlocal body, currency_marks
        for pattern in (CURRENCY_PREFIX_RE, CURRENCY_SUFFIX_RE):
            body, found = pattern.subn("", body)
            currency_marks += found
        body = body.strip()

    strip_currency()
    bracketed = body.startswith("(") and body.endswith(")")
    negative = bracketed or body.startswith("-")
    if bracketed:
        body = body[1:-1].strip()
    elif negative:
        body = body[1:].strip()
    strip_currency()  # the mark may sit inside the sign or brackets

    if currency_marks > 1 or not PLAIN_NUMBER_RE.fullmatch(body):
        return unchanged

    integer_part, point, decimals = body.partition(".")
    digits = integer_part.replace(",", "")
    grouped = "," in integer_part

    if len(digits) > 1 and digits.startswith("0"):
        return unchanged  # an ID or phone number such as 00412
    if (
        len((digits + decimals).lstrip("0")) > MAX_SIGNIFICANT_DIGITS
        or len(decimals) > MAX_DECIMAL_PLACES
    ):
        return unchanged

    bare_integer = not (point or grouped or currency_marks)
    if bare_integer and len(digits) > MAX_BARE_INTEGER_DIGITS:
        return unchanged
    if bare_integer and bracketed and (len(digits) < 3 or 1900 <= int(digits) <= 2099):
        return unchanged  # more likely a list marker or a year than a negative

    number = digits + point + decimals
    value: Any = float(number) if point or currency_marks else int(number)
    if negative:
        value = -value

    if point or currency_marks:
        return value, "#,##0." + "0" * max(2, len(decimals))
    return value, "#,##0" if grouped else None


def _write_cell(ws: Any, row: int, column: int, value: Any) -> Any:
    """Write a value, keeping text as text.

    openpyxl would otherwise treat text starting "=" as a formula, and text such
    as "#N/A" as an error value.
    """
    cell = ws.cell(row=row, column=column, value=value)
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


def build_excel(payload: MergedDocumentPayload) -> io.BytesIO:
    """Build an in-memory .xlsx workbook from MergedDocumentPayload."""
    if not payload.sheets:
        raise HTTPException(status_code=400, detail="No sheets provided for Excel export.")

    wb = Workbook()
    # Remove default sheet after creating sheets
    default_ws = wb.active
    used_names: set[str] = set()

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    cell_font = Font(name="Calibri", size=11)
    cell_align = Alignment(vertical="center", wrap_text=True)

    for sheet_data in payload.sheets:
        title = _sanitize_sheet_name(sheet_data.sheet_name, used_names)
        ws = wb.create_sheet(title=title)

        headers = sheet_data.headers or []
        col_widths: dict[int, int] = {}

        if headers:
            for col_idx, h_val in enumerate(headers, start=1):
                cell = _write_cell(ws, 1, col_idx, h_val)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = header_align
                col_widths[col_idx] = max(col_widths.get(col_idx, 10), len(str(h_val)))
            ws.row_dimensions[1].height = 24

        is_notes = headers == NOTES_HEADERS and title.startswith(NOTES_SHEET_NAME)
        start_row = 2 if headers else 1
        for r_offset, row_vals in enumerate(sheet_data.rows):
            row_idx = start_row + r_offset
            for col_idx, raw_val in enumerate(row_vals, start=1):
                if is_notes and col_idx == 2:
                    parsed_val, num_fmt = str(raw_val), None  # free text
                else:
                    parsed_val, num_fmt = _parse_numeric_cell(str(raw_val))
                cell = _write_cell(ws, row_idx, col_idx, parsed_val)
                cell.font = cell_font
                cell.alignment = cell_align
                if num_fmt:
                    cell.number_format = num_fmt
                display_len = len(str(raw_val))
                col_widths[col_idx] = max(col_widths.get(col_idx, 10), display_len)

        for col_idx, max_len in col_widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 45)

    if default_ws is not None and len(wb.worksheets) > 1:
        wb.remove(default_ws)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _strip_table_borders(table: Any) -> None:
    """Remove all borders from a python-docx table at the XML level."""
    tbl_pr = table._tbl.tblPr
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    tbl_pr.append(borders)


def _set_cell_padding(cell: Any, top: int = 80, bottom: int = 80, left: int = 120, right: int = 120) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def _shade_cell(cell: Any, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def build_word(payload: MergedDocumentPayload) -> io.BytesIO:
    """Build an in-memory .docx document from MergedDocumentPayload."""
    if not payload.pages:
        raise HTTPException(status_code=400, detail="No pages provided for Word export.")

    doc = Document()
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)

    align_map = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
    }

    for page_idx, blocks in enumerate(payload.pages):
        if page_idx > 0:
            doc.add_page_break()

        for block in blocks:
            if block.kind == "single":
                p = doc.add_paragraph()
                p.alignment = align_map.get(block.alignment, WD_ALIGN_PARAGRAPH.LEFT)
                p.paragraph_format.space_after = Pt(6)
                run = p.add_run(block.text)
                run.bold = block.is_bold

            elif block.kind == "split_row":
                tbl = doc.add_table(rows=1, cols=2)
                tbl.autofit = False
                _strip_table_borders(tbl)
                left_cell = tbl.cell(0, 0)
                right_cell = tbl.cell(0, 1)
                left_cell.width = Inches(3.25)
                right_cell.width = Inches(3.25)

                lp = left_cell.paragraphs[0]
                lp.alignment = WD_ALIGN_PARAGRAPH.LEFT
                lp.paragraph_format.space_after = Pt(4)
                lp.add_run(block.left_text)

                rp = right_cell.paragraphs[0]
                rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                rp.paragraph_format.space_after = Pt(4)
                rp.add_run(block.right_text)

            elif block.kind == "table":
                headers = block.table_headers or []
                rows = block.table_rows or []
                num_cols = max(
                    len(headers),
                    max((len(r) for r in rows), default=0),
                    1,
                )
                total_rows = (1 if headers else 0) + len(rows)
                if total_rows == 0:
                    continue

                tbl = doc.add_table(rows=total_rows, cols=num_cols)
                tbl.style = "Table Grid"

                row_cursor = 0
                if headers:
                    for col_idx in range(num_cols):
                        cell = tbl.cell(0, col_idx)
                        _set_cell_padding(cell)
                        _shade_cell(cell, "E9EFF7")
                        p = cell.paragraphs[0]
                        p.paragraph_format.space_after = Pt(2)
                        val = headers[col_idx] if col_idx < len(headers) else ""
                        run = p.add_run(str(val))
                        run.bold = True
                    row_cursor = 1

                for r_idx, row_vals in enumerate(rows):
                    for col_idx in range(num_cols):
                        cell = tbl.cell(row_cursor + r_idx, col_idx)
                        _set_cell_padding(cell)
                        p = cell.paragraphs[0]
                        p.paragraph_format.space_after = Pt(2)
                        val = row_vals[col_idx] if col_idx < len(row_vals) else ""
                        p.add_run(str(val))

                spacer = doc.add_paragraph()
                spacer.paragraph_format.space_after = Pt(6)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ---------------------------------------------------------------------------
# FastAPI Routes
# ---------------------------------------------------------------------------


@app.get("/")
async def serve_index() -> FileResponse:
    """Serve the single-file frontend UI."""
    index_path = os.path.join(os.path.dirname(__file__), "static", "index.html")
    if not os.path.exists(index_path):
        raise HTTPException(status_code=500, detail="Frontend static/index.html not found.")
    return FileResponse(index_path)


@app.post("/extract", response_model=MergedDocumentPayload)
async def extract_documents(
    request: Request,
    files: list[UploadFile] = File(...),
    mode: Literal["auto", "excel", "word"] = Form("auto"),
) -> MergedDocumentPayload:
    """Validate, OCR, and merge 1-15 uploaded document images."""
    _check_rate_limit(request)

    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        raise HTTPException(
            status_code=500,
            detail="GEMINI_API_KEY environment variable is not configured.",
        )

    if not files or len(files) > MAX_BATCH_SIZE:
        raise HTTPException(
            status_code=400,
            detail=f"Please upload between 1 and {MAX_BATCH_SIZE} images.",
        )

    prepared_images: list[tuple[int, str, bytes]] = []
    failed_pages: list[PageError] = []

    for idx, upload in enumerate(files):
        fname = upload.filename or f"page_{idx + 1}.jpg"
        raw = await upload.read()
        if len(raw) > MAX_FILE_SIZE_BYTES:
            raise HTTPException(
                status_code=413,
                detail=f"File '{fname}' exceeds the 10 MB per-image limit.",
            )
        try:
            normalized_bytes = _validate_and_normalize_image(raw)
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

    client = genai.Client(api_key=api_key)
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
    )


@app.post("/export")
async def export_document(payload: MergedDocumentPayload) -> StreamingResponse:
    """Generate and stream the final .xlsx or .docx file from edited JSON."""
    clean_slug = _sanitize_filename(payload.filename)

    if payload.output_format == "excel":
        buf = build_excel(payload)
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ext = "xlsx"
    else:
        buf = build_word(payload)
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        ext = "docx"

    headers = {
        "Content-Disposition": f'attachment; filename="{clean_slug}.{ext}"'
    }
    return StreamingResponse(buf, media_type=media_type, headers=headers)
