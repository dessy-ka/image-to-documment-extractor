"""Joining page results into sheets or Word pages, and putting a replaced page back in order."""

from typing import Optional

from fastapi import HTTPException

from extractor.schemas import (
    ExcelSheetPayload,
    MergedDocumentPayload,
    PageExtractionResult,
    ProseBlock,
)
from extractor.text import _sanitize_sheet_name

NOTES_SHEET_NAME = "Page_Notes"
NOTES_HEADERS = ["Page", "Text"]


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
