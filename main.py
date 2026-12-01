"""Adaptive Batch Image-to-Document Extractor backend."""

import asyncio
from collections import defaultdict
import io
import logging
import os
import re
import time
from typing import Annotated, Any, Literal, Optional

from dotenv import load_dotenv
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from google import genai
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from starlette.formparsers import MultiPartParser
from PIL import Image, ImageOps, UnidentifiedImageError
from pydantic import BaseModel, BeforeValidator, Field, ValidationError

load_dotenv()  # a key already set in the shell wins over .env
logger = logging.getLogger("uvicorn.error")

MAX_BATCH_SIZE = 15
MAX_FILE_SIZE_BYTES = 10 * 1024 * 1024  # 10 MB per image
# Starlette writes uploads over 1 MB to a temporary file; keep a whole image in memory.
MultiPartParser.spool_max_size = MAX_FILE_SIZE_BYTES + 1024 * 1024
RATE_LIMIT_REQUESTS = 15
RATE_LIMIT_WINDOW_SECONDS = 60
GEMINI_CONCURRENCY = 5
GEMINI_TIMEOUT_SECONDS = 90
RETRY_DELAYS = (1.0, 3.0)  # seconds before each retry of a temporary error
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


# A text cell. A gap left by the editor arrives as null and means a blank cell.
Cell = Annotated[str, BeforeValidator(lambda value: "" if value is None else value)]


class ProseBlock(BaseModel):
    """Represents a single logical block in a prose/letter/mixed document."""

    kind: Literal["single", "split_row", "table"]
    text: str = ""
    alignment: Literal["left", "center", "right"] = "left"
    is_bold: bool = False
    left_text: str = ""
    right_text: str = ""
    table_headers: list[Cell] = Field(default_factory=list)
    table_rows: list[list[Cell]] = Field(default_factory=list)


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
    headers: list[Cell]
    rows: list[list[Cell]]
    # Where the content came from, so a replaced page can be put back in order.
    kind: Literal["table", "text", "notes"] = "table"
    headings: list[str] = Field(default_factory=list)  # as printed on the page
    source_page: int = 0  # page that started the sheet
    row_pages: list[int] = Field(default_factory=list)  # page of each row
    continued_pages: list[int] = Field(default_factory=list)  # had no headings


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
    page_numbers: list[int] = Field(default_factory=list)  # page of each entry


# ---------------------------------------------------------------------------
# Helpers: Rate Limiting, Sanitization, & Image Pre-Processing
# ---------------------------------------------------------------------------


def _get_client_ip(request: Request) -> str:
    """The connection's address. X-Forwarded-For is anyone's to set, so it is only
    believed when TRUST_FORWARDED_FOR=1 because a proxy you run sets it."""
    if os.environ.get("TRUST_FORWARDED_FOR") == "1":
        forwarded = request.headers.get("x-forwarded-for")
        if forwarded:
            return forwarded.split(",")[-1].strip()  # the address the proxy saw
    return request.client.host if request.client else "unknown"


def _check_rate_limit(request: Request) -> None:
    ip = _get_client_ip(request)
    now = time.monotonic()
    cutoff = now - RATE_LIMIT_WINDOW_SECONDS
    for key in [k for k, v in _rate_limit_store.items() if not v or v[-1] <= cutoff]:
        del _rate_limit_store[key]  # forget clients that have gone quiet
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
            if img_check.width * img_check.height > Image.MAX_IMAGE_PIXELS:
                raise ValueError(
                    "Image is too large (over 40 megapixels). Resize it and try again."
                )
            img_check.verify()
    except ValueError:
        raise
    except Image.DecompressionBombError as exc:
        raise ValueError("Image is too large (over 40 megapixels). Resize it and try again.") from exc
    except (UnidentifiedImageError, SyntaxError, OSError) as exc:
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
    except (OSError, SyntaxError, ValueError, Image.DecompressionBombError) as exc:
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


def _row_pages(sheet: ExcelSheetPayload) -> list[int]:
    """The page of every row, even if the list sent back by the editor is short."""
    pages = sheet.row_pages[: len(sheet.rows)]
    filler = pages[-1] if pages else sheet.source_page
    return pages + [filler] * (len(sheet.rows) - len(pages))


def _insert_rows(
    sheet: ExcelSheetPayload,
    page_num: int,
    headers: list[str],
    rows: list[list[str]],
) -> None:
    """Add a page's rows ahead of any later page's, widening whichever side is narrower."""
    pages = _row_pages(sheet)
    at = next((i for i, page in enumerate(pages) if page > page_num), len(pages))
    sheet.headers, sheet.rows = _fit_table(
        sheet.headers + headers[len(sheet.headers):],
        sheet.rows[:at] + rows + sheet.rows[at:],
    )
    sheet.row_pages = pages[:at] + [page_num] * len(rows) + pages[at:]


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
            kind="text",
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


# The latest table in reading order, with its printed headings.
TableRef = Optional[tuple[ExcelSheetPayload, list[str]]]


def _first_sheet(sheets: list[ExcelSheetPayload]) -> Optional[ExcelSheetPayload]:
    """The sheet that tables with the same headings are gathered into."""
    return next((s for s in sheets if s.kind != "notes"), None)


def _headers_untouched(sheet: ExcelSheetPayload) -> bool:
    """True unless the headings were changed or added to by hand."""
    printed = len(sheet.headings)
    generated = [f"Column_{i + 1}" for i in range(printed, len(sheet.headers))]
    return sheet.headers == sheet.headings + generated


def _place_sheet(
    sheets: list[ExcelSheetPayload], sheet: ExcelSheetPayload
) -> ExcelSheetPayload:
    """Insert a new sheet in page order, ahead of the notes sheet."""
    if _first_sheet(sheets) is None:
        sheet.sheet_name = "Extracted_Records"
    sheet.sheet_name = _sanitize_sheet_name(
        sheet.sheet_name, {s.sheet_name for s in sheets}
    )
    _insert_sheet(sheets, sheet)
    return sheet


def _insert_sheet(sheets: list[ExcelSheetPayload], sheet: ExcelSheetPayload) -> None:
    at = next(
        (
            i
            for i, other in enumerate(sheets)
            if other.kind == "notes" or other.source_page > sheet.source_page
        ),
        len(sheets),
    )
    sheets.insert(at, sheet)


def _move_forward(
    sheets: list[ExcelSheetPayload], sheet: ExcelSheetPayload, page_num: int
) -> None:
    """Reorder a sheet that now starts on an earlier page than it did."""
    if sheet.source_page > page_num:
        # The page that used to come first may have repeated the headings.
        pages = _row_pages(sheet)
        if sheet.headings and sheet.source_page in pages:
            at = pages.index(sheet.source_page)
            if not _drop_repeated_header(sheet.headings, [sheet.rows[at]]):
                del sheet.rows[at], pages[at]
                sheet.row_pages = pages
        sheets.remove(sheet)
        sheet.source_page = page_num
        _insert_sheet(sheets, sheet)


def _add_notes(
    sheets: list[ExcelSheetPayload], page_num: int, notes: list[str]
) -> None:
    rows = [[str(page_num), note.strip()] for note in notes if note.strip()]
    if not rows:
        return
    target = next((s for s in sheets if s.kind == "notes"), None)
    if target is None:
        target = ExcelSheetPayload(
            sheet_name=_sanitize_sheet_name(
                NOTES_SHEET_NAME, {s.sheet_name for s in sheets}
            ),
            kind="notes",
            headers=list(NOTES_HEADERS),
            rows=[],
            source_page=page_num,
        )
        sheets.append(target)
    _insert_rows(target, page_num, [], rows)


def _table_before(sheets: list[ExcelSheetPayload], page_num: int) -> TableRef:
    """The table that was latest in reading order when `page_num` began."""
    latest: Optional[tuple[int, ExcelSheetPayload]] = None
    for sheet in sheets:
        if sheet.kind != "table":
            continue
        earlier = [p for p in (sheet.source_page, *_row_pages(sheet)) if p < page_num]
        if earlier and (latest is None or max(earlier) >= latest[0]):
            latest = (max(earlier), sheet)
    return (latest[1], latest[1].headings) if latest else None


def _claim_continuations(
    sheets: list[ExcelSheetPayload],
    target: ExcelSheetPayload,
    headings: list[str],
    page_num: int,
) -> None:
    """Move the unheaded pages that directly follow `page_num` under its table.

    This only finds work when a page is replaced: while it was missing, those
    pages had to go under an earlier table or onto a sheet of their own.
    """
    tables = [s for s in sheets if s.kind == "table"]
    later = {p for s in tables for p in (s.source_page, *_row_pages(s)) if p > page_num}
    for page in sorted(later):
        source = next((s for s in tables if page in s.continued_pages), None)
        if source is None:
            return  # a page with its own table ends the run
        if source is target:
            continue
        pairs = list(zip(source.rows, _row_pages(source)))
        moving = [row for row, row_page in pairs if row_page == page]
        if not moving:
            continue
        width = _continuation_width(moving, headings, target)
        if width is None or not (source.headings or _headers_untouched(source)):
            return
        source.rows = [row for row, row_page in pairs if row_page != page]
        source.row_pages = [row_page for _, row_page in pairs if row_page != page]
        source.continued_pages.remove(page)
        moving = [_fit_row(row, width) for row in moving]
        if headings:
            moving = _drop_repeated_header(headings, moving)
        _insert_rows(target, page, [], moving)
        target.continued_pages.append(page)
        if not source.rows and not source.headings:
            sheets.remove(source)


def _settle_first_sheet(sheets: list[ExcelSheetPayload]) -> None:
    """Restore the first sheet's role after a replaced page lands ahead of it."""
    first = _first_sheet(sheets)
    if first is None:
        return
    others = [s for s in sheets if s is not first and s.kind != "notes"]
    for other in others:
        if other.sheet_name == "Extracted_Records":
            suffix = "_Text" if other.kind == "text" else ""
            other.sheet_name = _sanitize_sheet_name(
                f"Page_{other.source_page}{suffix}", {s.sheet_name for s in sheets}
            )
    first.sheet_name = "Extracted_Records"

    for other in others:
        if not (
            first.headings
            and other.headings
            and _headers_match(first.headings, other.headings)
            and _headers_untouched(other)
        ):
            continue
        _insert_rows(first, other.source_page, other.headers, [])
        pairs = list(zip(other.rows, _row_pages(other)))
        for page in sorted({row_page for _, row_page in pairs}):
            rows = [row for row, row_page in pairs if row_page == page]
            _insert_rows(first, page, [], _drop_repeated_header(first.headings, rows))
        first.continued_pages.extend(other.continued_pages)
        sheets.remove(other)


def _add_excel_page(
    sheets: list[ExcelSheetPayload],
    raw_page: PageExtractionResult,
    page_num: int,
    last_table: TableRef,
) -> TableRef:
    """Merge one page into the sheets and return the latest table in reading order.

    Pages normally arrive in order. A replaced page arrives late, and its content
    goes ahead of the pages that follow it.
    """
    # Read whatever the page holds, even if it disagrees with `layout_type`.
    page = _remove_repeated_table(raw_page)
    _add_notes(sheets, page_num, page.notes)
    own_table: TableRef = None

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
            _insert_rows(target, page_num, [], rows)
            target.continued_pages.append(page_num)
            own_table = last_table  # still the same table, with its headings
        else:
            headers, rows = _fit_table(headings, page.rows)
            first = _first_sheet(sheets)
            if first and headings and _headers_match(first.headings, headings):
                target = first
                _insert_rows(
                    target, page_num, headers, _drop_repeated_header(headings, rows)
                )
                _move_forward(sheets, target, page_num)
            else:
                target = _place_sheet(
                    sheets,
                    ExcelSheetPayload(
                        sheet_name=f"Page_{page_num}",
                        headers=headers,
                        rows=rows,
                        headings=headings,
                        source_page=page_num,
                        row_pages=[page_num] * len(rows),
                        continued_pages=[] if headings else [page_num],
                    ),
                )
            own_table = last_table = (target, headings)

    for sheet, headings, is_table in _prose_to_sheets(
        _repair_blocks(page.blocks), page_num
    ):
        first = _first_sheet(sheets)
        if first and headings and _headers_match(first.headings, headings):
            target = first
            _insert_rows(
                target,
                page_num,
                sheet.headers,
                _drop_repeated_header(headings, sheet.rows),
            )
            _move_forward(sheets, target, page_num)
        else:
            sheet.headings = headings
            sheet.source_page = page_num
            sheet.row_pages = [page_num] * len(sheet.rows)
            target = _place_sheet(sheets, sheet)
        if is_table:
            own_table = last_table = (target, headings)

    if own_table:
        _claim_continuations(sheets, *own_table, page_num)
    _settle_first_sheet(sheets)
    return last_table


def _merge_excel_pages(
    valid_pages: list[tuple[int, PageExtractionResult]],
) -> list[ExcelSheetPayload]:
    sheets: list[ExcelSheetPayload] = []
    last_table: TableRef = None
    for idx, page in valid_pages:
        last_table = _add_excel_page(sheets, page, idx + 1, last_table)

    if not sheets:
        sheets.append(
            ExcelSheetPayload(
                sheet_name="Extracted_Records",
                headers=["Column_1"],
                rows=[],
            )
        )
    return sheets


def _square_table(block: ProseBlock) -> ProseBlock:
    """Give a table's rows one width, so the editor has a cell for every column."""
    if block.kind != "table":
        return block
    width = max([len(block.table_headers), *(len(row) for row in block.table_rows)])
    return block.model_copy(
        update={
            "table_headers": _fit_row(block.table_headers, width)
            if block.table_headers
            else [],
            "table_rows": [_fit_row(row, width) for row in block.table_rows],
        }
    )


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
        blocks = [_square_table(block) for block in blocks]
        pages.append(blocks or [ProseBlock(kind="single", text="")])
    return pages


def _insert_replacement(
    document: MergedDocumentPayload, page_index: int, page: PageExtractionResult
) -> None:
    """Put a re-extracted page into the document, keeping edits already made."""
    page_num = page_index + 1
    if document.output_format == "excel":
        document.sheets = list(document.sheets or [])
        _add_excel_page(
            document.sheets, page, page_num, _table_before(document.sheets, page_num)
        )
        return

    pages = list(document.pages or [])
    numbers = list(document.page_numbers)
    if len(numbers) != len(pages):
        raise HTTPException(
            status_code=400, detail="The current document has lost its page numbers."
        )
    at = next((i for i, n in enumerate(numbers) if n > page_num), len(numbers))
    pages.insert(at, _merge_word_pages([(page_index, page)])[0])
    numbers.insert(at, page_num)
    document.pages, document.page_numbers = pages, numbers


# ---------------------------------------------------------------------------
# Helpers: Excel & Word File Generators (Strictly In-Memory)
# ---------------------------------------------------------------------------


def _sanitize_sheet_name(name: str, existing: set[str]) -> str:
    cleaned = INVALID_SHEET_CHARS_RE.sub("_", _xml_safe(name).strip()) or "Sheet"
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


# Characters XML 1.0 cannot hold; they make Excel and Word files fail to save or open.
_XML_ILLEGAL = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


def _xml_safe(value: Any) -> Any:
    return _XML_ILLEGAL.sub("", value) if isinstance(value, str) else value


def _write_cell(ws: Any, row: int, column: int, value: Any) -> Any:
    """Write a value, keeping text as text.

    openpyxl would otherwise treat text starting "=" as a formula, and text such
    as "#N/A" as an error value.
    """
    value = _xml_safe(value)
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
    # Schema order matters to Word: borders come after the table width, indent
    # and alignment, and before shading, layout and cell margins.
    after = [
        tbl_pr.find(qn(f"w:{name}"))
        for name in ("tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
                     "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd")
    ]
    anchor = next((el for el in reversed(after) if el is not None), None)
    if anchor is not None:
        anchor.addnext(borders)
    else:
        tbl_pr.insert(0, borders)


def _set_cell_padding(cell: Any, top: int = 80, bottom: int = 80, left: int = 120, right: int = 120) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    # tcMar precedes textDirection, tcFitText, vAlign and hideMark in the schema.
    later = [tc_pr.find(qn(f"w:{n}")) for n in ("textDirection", "tcFitText", "vAlign", "hideMark")]
    later = [el for el in later if el is not None]
    if later:
        later[0].addprevious(tc_mar)
    else:
        tc_pr.append(tc_mar)


def _shade_cell(cell: Any, hex_color: str) -> None:
    shading = parse_xml(
        f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{hex_color}"/>'
    )
    tc_pr = cell._tc.get_or_add_tcPr()
    # shd follows tcW, gridSpan, vMerge and tcBorders, and precedes everything else.
    before = [tc_pr.find(qn(f"w:{n}")) for n in ("tcW", "gridSpan", "hMerge", "vMerge", "tcBorders")]
    before = [el for el in before if el is not None]
    if before:
        before[-1].addnext(shading)
    else:
        tc_pr.insert(0, shading)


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

    section = doc.sections[0]
    half_width = (section.page_width - section.left_margin - section.right_margin) // 2

    def add_split_rows(group: list[ProseBlock]) -> None:
        """One borderless table for a run of split rows, so Word does not merge them."""
        tbl = doc.add_table(rows=len(group), cols=2)
        tbl.autofit = False
        _strip_table_borders(tbl)
        for row_idx, item in enumerate(group):
            for col_idx, (text, align) in enumerate(
                ((item.left_text, WD_ALIGN_PARAGRAPH.LEFT), (item.right_text, WD_ALIGN_PARAGRAPH.RIGHT))
            ):
                cell = tbl.cell(row_idx, col_idx)
                cell.width = half_width
                para = cell.paragraphs[0]
                para.alignment = align
                para.paragraph_format.space_after = Pt(4)
                para.add_run(_xml_safe(text))

    def table_before() -> bool:
        body = doc.element.body
        last = [el for el in body if el.tag != qn("w:sectPr")][-1:] or [None]
        return last[0] is not None and last[0].tag == qn("w:tbl")

    for page_idx, blocks in enumerate(payload.pages):
        if page_idx > 0:
            doc.add_page_break()

        pending: list[ProseBlock] = []
        for block in [*blocks, None]:
            if block is not None and block.kind == "split_row":
                pending.append(block)
                continue
            if pending:
                if table_before():
                    doc.add_paragraph().paragraph_format.space_after = Pt(0)
                add_split_rows(pending)
                pending = []
            if block is None:
                break
            if block.kind == "table" and table_before():
                doc.add_paragraph().paragraph_format.space_after = Pt(0)

            if block.kind == "single":
                p = doc.add_paragraph()
                p.alignment = align_map.get(block.alignment, WD_ALIGN_PARAGRAPH.LEFT)
                p.paragraph_format.space_after = Pt(6)
                run = p.add_run(_xml_safe(block.text))
                run.bold = block.is_bold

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
                        run = p.add_run(_xml_safe(str(val)))
                        run.bold = True
                    row_cursor = 1

                for r_idx, row_vals in enumerate(rows):
                    for col_idx in range(num_cols):
                        cell = tbl.cell(row_cursor + r_idx, col_idx)
                        _set_cell_padding(cell)
                        p = cell.paragraphs[0]
                        p.paragraph_format.space_after = Pt(2)
                        val = row_vals[col_idx] if col_idx < len(row_vals) else ""
                        p.add_run(_xml_safe(str(val)))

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
