"""Data shapes used between the browser, the model and the file builders."""

from typing import Annotated, Literal, Optional

from pydantic import BaseModel, BeforeValidator, Field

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
