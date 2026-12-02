# Implementation & Technical Specification

## 1. System Overview

The **Adaptive Batch Image-to-Document Extractor** is a stateless web application that converts 1–15 document photographs into editable, styled **Excel (`.xlsx`)** workbooks or **Word (`.docx`)** documents.

### Architecture
```mermaid
flowchart LR
    UI["Browser UI (static/index.html)<br/>Tailwind CSS + Canvas <=1600px JPEG"] -->|"POST /extract (multipart/form-data)"| API["FastAPI Backend (main.py)"]
    API -->|"Pillow verify + EXIF transpose<br/>(io.BytesIO)"| Pool["asyncio.gather + Semaphore(5)"]
    Pool -->|"Structured Vision OCR"| Gemini["gemini-3.8-flash<br/>(PageExtractionResult JSON)"]
    Gemini -->|"Per-page results / PageError"| API
    API -->|"MergedDocumentPayload JSON"| UI
    UI -->|"User edits in state"| UI
    UI -->|"POST /export (JSON)"| API
    API -->|"build_excel / build_word (BytesIO)"| Stream["StreamingResponse (.xlsx / .docx)"]
```

### Repository Layout
- `main.py` — FastAPI application: routes, upload size middleware and the API-key check.
- `extractor/` — the backend logic: `config.py` (limits, model, timeouts), `schemas.py` (data shapes), `limits.py` (rate limit), `text.py` (name and text cleaning), `images.py` (image checks), `extraction.py` (Gemini call and retries), `merging.py` (page merging and page replacement), `exporters.py` (`.xlsx`/`.docx` builders).
- `static/index.html` — Page markup. Styles are in `static/app.css` and the Tailwind theme in `tailwind.config.js`.
- `static/app-*.js` — Vanilla JS frontend, plain `<script>` files loaded in order (`state`, `queue`, `extract`, `preview`, `excel-editor`, `word-editor`, `export`, `utils`). They share one global scope, so no bundler is needed.
- `static/tailwind.css` — Built Tailwind styles (about 20 KB), committed. Made from `static/input.css` and `tailwind.config.js` by `tools/build_css.py`, which downloads the Tailwind v3.4.17 standalone program once into `.tools/` (checksum checked). The start scripts rebuild when a page file changed; CI runs `python tools/build_css.py --check`.
- `requirements.txt` — Python package dependencies.
- `.env.example` — Environment template (`GEMINI_API_KEY`).
- `app_script/windows/` — `install_requirements.ps1`, `install_requirements.bat`, `start_server.ps1`, `start_server.bat` (Windows virtual-environment bootstrap, dependency install, and `uvicorn` launcher).
- `app_script/linux_mac/` — `install_requirements.sh`, `start_server.sh` (Linux/macOS virtual-environment bootstrap, dependency install, and `uvicorn` launcher).
- `docs/SETUP.md` — Installation and usage guide.
- `docs/IMPLEMENTATION.md` — This technical specification.

---

## 2. Backend Specifications (`main.py` and `extractor/`)

Function names below are unchanged; each now lives in the `extractor/` module named in the layout above.

### Configuration & Limits
| Constant | Value | Purpose |
| :--- | :--- | :--- |
| `MAX_BATCH_SIZE` | `15` | Maximum images per `/extract` request |
| `MAX_FILE_SIZE_BYTES` | `10 * 1024 * 1024` (10 MB) | Maximum raw size per uploaded image |
| `RATE_LIMIT_REQUESTS` | `15` | Max `/extract` and `/replace-page` requests per IP per window |
| `RATE_LIMIT_WINDOW_SECONDS` | `60` | Sliding-window duration in seconds |
| `GEMINI_CONCURRENCY` | `5` | Max concurrent Gemini calls |
| `GEMINI_MODEL` | `"gemini-3.8-flash"` (overridable via `GEMINI_MODEL` env var) | Vision OCR model |
| `Image.MAX_IMAGE_PIXELS` | `40_000_000` | Pillow decompression-bomb guard |

### Pydantic Data Models
- **`ProseBlock`**: Represents one logical block in a prose/letter/mixed document.
  - `kind`: `"single" | "split_row" | "table"`
  - `text`, `alignment` (`"left" | "center" | "right"`), `is_bold` (for `"single"`)
  - `left_text`, `right_text` (for `"split_row"`)
  - `table_headers`, `table_rows` (for `"table"`)
- **`PageExtractionResult`**: Structured schema enforced on Gemini's JSON output (the model's default temperature is used).
  - `layout_type`: `"tabular" | "prose"`
  - `suggested_filename`: `str`
  - `headers`, `rows` (populated for `"tabular"`)
  - `blocks`: `list[ProseBlock]` (populated for `"prose"`)
  - `notes`: `list[str]`, text outside the table on a tabular page
  - `is_readable`, `unreadable_reason`: set when the page cannot be read reliably
- **`ExcelSheetPayload`**: `sheet_name`, `headers`, `rows`, plus where the content came from: `kind` (`"table" | "text" | "notes"`), `headings` (as printed), `source_page`, `row_pages` (page of each row) and `continued_pages` (pages that had no headings). Page numbers start at 1.
- Table cells accept `null` and read it as a blank cell.
- **`PageError`**: `page_index`, `filename`, `reason`.
- **`MergedDocumentPayload`**: Shared contract returned by `POST /extract` and accepted by `POST /export`.
  - `output_format`: `"excel" | "word"`
  - `filename`, `pages_processed`, `failed_pages`
  - `sheets`: `Optional[list[ExcelSheetPayload]]`
  - `pages`: `Optional[list[list[ProseBlock]]]`
  - `page_numbers`: `list[int]`, the page of each entry in `pages`

### API Endpoints
- **`GET /` (`serve_index`)**: Serves `static/index.html` via `FileResponse` (with `/static` mounted for the styles and scripts).
- **`POST /extract` (`extract_documents`)**:
  - Accepts `files: list[UploadFile]` and `mode: Literal["auto", "excel", "word"] = "auto"`.
  - Enforces rate limiting (`429`), `GEMINI_API_KEY` presence (`500`), batch size (`400`) and total request size (`413`). A file over 10 MB, an image over 40 megapixels or a damaged image fails only its own page.
  - Validates magic bytes and normalizes EXIF orientation in memory; records per-page failures in `failed_pages` (returns `422` if all pages fail).
  - Resolves `output_format` from `mode` or majority vote across valid pages (defaulting to `"excel"` on ties) and merges all valid pages.
- **`POST /replace-page` (`replace_page`)**:
  - Accepts `file`, `page_index` and `document` (JSON sent as a file part, because plain form fields are limited to 1 MB).
  - Only a page listed in `failed_pages` can be replaced (`400`). A bad image, model error or empty page returns `422` with a readable reason and changes nothing.
  - Inserts the page into the supplied document in page order, keeping edits, and returns the document.
- **`POST /export` (`export_document`)**:
  - Accepts `MergedDocumentPayload` JSON, generates `.xlsx` or `.docx` in `io.BytesIO`, and streams it with `StreamingResponse` and `Content-Disposition: attachment`.

### Backend Functions Reference
| Function | Role |
| :--- | :--- |
| `_get_client_ip(request)` | Returns the connection address; uses the last `X-Forwarded-For` entry only when `TRUST_FORWARDED_FOR=1`. |
| `_check_rate_limit(request)` | Sliding-window in-memory per-IP rate limiter (`HTTP 429`); forgets idle clients. Called by the `limit_uploads` middleware before the body is read, which also rejects bodies over `MAX_BODY_BYTES` (`413`). |
| `_sanitize_filename(name, fallback)` | Produces a safe filename slug (max 80 chars). |
| `_validate_and_normalize_image(raw_bytes)` | Runs `Image.verify()`, re-opens image, applies `ImageOps.exif_transpose()`, flattens alpha onto white, and exports JPEG bytes (`quality=90`). |
| `_build_extraction_prompt(mode)` | Builds mode-specific OCR instructions (`auto`, `excel`, `word`). |
| `_extract_single_page(...)` | Calls `client.aio.models.generate_content` under `asyncio.Semaphore(5)`, retries temporary errors (429, 5xx, timeouts) after 1 s and 3 s, uses a 90 s timeout, and parses `PageExtractionResult`. A cut-off or unreadable reply raises a readable error. |
| `_page_problem(page)` | Returns the reason a page produced nothing usable (unreadable or empty), so it is listed in `failed_pages`. |
| `_fit_table(headers, rows)` | Gives headings and rows one width, adding `Column_N` headings rather than cutting off cells. |
| `_remove_repeated_table(page)` | Drops one copy when the model returns the same table both at top level and as a block. |
| `_repair_blocks(blocks)` | Relabels a block whose only text is in another kind's fields, so it is not lost. |
| `_headers_match(h1, h2)` | Case-insensitive stripped comparison of two header lists. |
| `_prose_to_sheets(blocks, page_num)` | Converts prose/embedded-table blocks into `ExcelSheetPayload` items when a mixed batch resolves to Excel. |
| `_merge_excel_pages(valid_pages)` | Merges matching-schema pages into `Extracted_Records` (deduplicating repeated header rows), joins pages without headings to the previous table of the same width, places distinct schemas on `Page_<N>` sheets and puts notes on `Page_Notes`. |
| `_merge_word_pages(valid_pages)` | Groups each page's content: notes as paragraphs, any top-level table as a `table` block, then its `ProseBlock` list. Table rows are padded to one width. |
| `_add_excel_page(sheets, page, page_num, last_table)` | Merges one page into the sheets. Used both by `_merge_excel_pages` and by page replacement, where the page arrives out of order. |
| `_insert_rows(...)`, `_place_sheet(...)` | Put rows and new sheets in page order. |
| `_claim_continuations(...)`, `_settle_first_sheet(sheets)` | After a replacement, move following unheaded pages under the new table and restore the first sheet's role. |
| `_insert_replacement(document, page_index, page)` | Puts a re-extracted page into an existing Word or Excel document. |
| `_sanitize_sheet_name(name, existing)` | Strips `: \ / ? * [ ]`, caps at 31 chars, and deduplicates worksheet names. |
| `_xml_safe(value)` | Removes control characters that cannot be stored in `.xlsx` or `.docx` files. |
| `_write_cell(ws, row, column, value)` | Writes a cell, forcing strings to text so they never become formulas or error values. |
| `_parse_numeric_cell(raw)` | Converts only clear numbers (comma-grouped thousands, point decimals, one optional `GHS`, `GH₵`, `GH¢`, `₵`, `$`, `€` or `£` mark, minus or accounting brackets) to `(int/float, format)`. Leading-zero codes, long identifiers, more than 15 significant digits and anything ambiguous stay `str`. |
| `build_excel(payload)` | Generates styled `.xlsx` with `#1F4E78` navy headers, bold white text, numeric formatting, and auto-fitted column widths (max `45`). |
| `_strip_table_borders(table)` | Replaces the table's borders with none, inserted in schema order after the table width. |
| `_set_cell_padding(cell, ...)` | Sets `w:tcMar` cell padding in `dxa`, in schema order. |
| `_shade_cell(cell, hex_color)` | Applies `w:shd` (`w:val="clear"`) background fill to header cells, in schema order. |
| `build_word(payload)` | Generates `.docx` with `Calibri 11pt` default font, page breaks between pages, aligned paragraphs, borderless 2-column tables (one per run of `split_row` blocks, half the text width per column), and `Table Grid` embedded tables. |

---

## 3. Frontend Specifications (`static/index.html`)

Built with **Tailwind CSS** (built into `static/tailwind.css`) and state-driven Vanilla JavaScript (`currentPayload` as the single source of truth):

### Client-Side Constants
- `MAX_BATCH = 15`, `MAX_EDGE = 1600`, `JPEG_QUALITY = 0.85`.

### Stage 1 — Queue & Image Optimization
- `compressImage(file)` — Resizes images exceeding `1600px` on the longest edge via offscreen `<canvas>` and exports JPEG at `85%` quality.
- `handleFiles(fileList)` — Enforces the 15-image queue cap and appends compressed items. The drop area and the Select Images and Camera Photo buttons open hidden file inputs.
- `renderQueue()`, `removeQueueItem(idx)`, `moveQueueItem(idx, delta)`, `clearQueue()`, `setMode(mode)` — Manage the thumbnail strip, page order, and format mode (`auto`, `excel`, `word`).
- `runExtraction()` — Posts `FormData` to `POST /extract` and transitions to Stage 2. `setExtracting()` locks the queue until the response arrives; extraction also waits while images are being prepared.
- `request(url, options, fallback)`, `describeError(detail, fallback)` — Shared fetch with readable error messages.

### Stage 2 — Split-View Preview & Interactive Editing
- `enterStage2()`, `renderReferenceImage()`, `prevRefPage()`, `nextRefPage()`, `setMobileTab(tab)` — Renders the desktop split-view (reference image + editor) and mobile tab switcher.
- `renderFailedBanner()`, `dismissFailedBanner()`, `chooseReplacement(pageIndex)`, `replaceFailedPage(pageIndex, file)` — Displays per-page OCR errors and sends a new photo to `POST /replace-page`. `setReplacing()` locks the editor until it answers.
- **Excel Editor:** `renderExcelEditor()`, `switchSheet(idx)`, `updateExcelHeader(cIdx, val)`, `updateExcelCell(rIdx, cIdx, val)`, `addExcelRow()`, `deleteExcelRow(rIdx)`, `addExcelColumn()`.
- **Word Editor:** `renderWordEditor()`, `renderWordBlock(pIdx, bIdx, block)`, `updateWordText(...)`, `setWordAlign(...)`, `toggleWordBold(...)`, `deleteWordBlock(...)`, `addWordParagraph(...)`, `updateSplitRow(...)`, `updateWordTableHeader(...)`, `updateWordTableCell(...)`, `addWordTableRow(...)`, `deleteWordTableRow(...)`.

### Stage 3 — Export & Reset
- `exportDocument()` — Sends `currentPayload` to `POST /export` and triggers a browser download of `<filename>.xlsx` or `<filename>.docx`.
- `startOver()` — Revokes object URLs, clears `queue` and `currentPayload`, and returns to Stage 1.
