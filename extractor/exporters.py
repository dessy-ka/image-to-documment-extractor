"""Building the downloadable .xlsx and .docx files, entirely in memory."""

import io
import re
from typing import Any, Optional

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt
from fastapi import HTTPException
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from extractor.merging import NOTES_HEADERS, NOTES_SHEET_NAME
from extractor.schemas import MergedDocumentPayload, ProseBlock
from extractor.text import _sanitize_sheet_name, _xml_safe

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
