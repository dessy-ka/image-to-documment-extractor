# Adaptive Batch Image-to-Document Extractor

A stateless web application that converts **1–15 document images** into editable, styled **Excel (`.xlsx`)** workbooks or **Word (`.docx`)** documents using **Google Gemini Vision** OCR and **FastAPI**.

---

## Features

- **Batch Processing (Up to 15 Images):** Queue, reorder, or remove up to 15 images via drag-and-drop, file picker (mouse or keyboard), or mobile camera capture. The queue is locked while an extraction runs.
- **Client-Side Image Optimization:** Automatically resizes images exceeding `1600px` on the longest edge and compresses them to `85%` JPEG quality before upload.
- **Adaptive Layout Detection:**
  - `Auto-Detect`: Automatically chooses Excel or Word based on majority vote across valid pages (defaults to Excel on ties).
  - `Force Excel (.xlsx)`: Extracts tabular data, merges matching-schema pages into `Extracted_Records` (deduplicating repeated headers), joins continuation pages without headings to the previous table, places distinct schemas on separate `Page_<N>` sheets, and collects text outside the tables on `Page_Notes`.
  - `Force Word (.docx)`: Preserves prose paragraphs, alignment, bold formatting, borderless `split_row` layouts, and embedded tables.
- **Side-by-Side Review & Interactive Editing:** Inspect extracted content alongside the original reference image, edit cells/headers/rows/columns (Excel) or blocks/alignment/tables (Word), and replace failed pages: each goes back in page order and your edits are kept.
- **Stateless & In-Memory:** All image validation (`Pillow`), EXIF orientation normalization, OCR, and `.xlsx`/`.docx` generation happen in memory. Uploads are held in memory, and nothing is stored in the browser or on the server. One exception: while building an Excel file, `openpyxl` writes each sheet's XML to a short-lived temporary file that it deletes straight away.

---

## How Extracted Data Is Handled

| Case | What happens |
| :--- | :--- |
| Clear numbers (`1,250.00`, `GHS 50`, `(1,200.00)`) | Saved as numbers. `GHS`, `GH₵`, `GH¢`, `₵`, `$`, `€` and `£` are removed, so name the currency in the column heading. |
| Doubtful values (`12,50`, `1.250,00`, `12 15`, `00412`, `(2026)`, integers over 11 digits with no commas or currency) | Kept as text, exactly as written. A comma is read as a thousands separator and a point as the decimal mark, so `1.250` is saved as 1.25. |
| Text starting with `=` | Saved as text, never as a formula. |
| Row with more cells than headings | Extra `Column_N` headings are added; no cell is cut off. |
| Page with no column headings | Joined to the previous table when the column count matches. Check this when a batch mixes unrelated lists. |
| Text outside a table | `Page_Notes` sheet in Excel, saved as text; paragraphs above the table in Word, including text printed below it. |
| Replaced page | Its rows, notes or paragraphs are inserted in page order. Later pages without headings move under it when the column count fits. In an unusual mix of tables, check where those rows landed. |
| Short table row (Word) | Padded with blank cells. |
| Word layout | Consecutive two-sided lines (`split_row`) share one borderless table sized to the page's text width, and tables are never placed back to back. |
| Empty or unreadable page | Listed in `failed_pages` and not counted as processed. Unreadable pages rely on the model's judgement, so still compare results with the photo. |

---

## Hosting Notes

- A `GEMINI_API_KEY` set in the shell takes priority over `.env`.
- The rate limit (15 extractions per minute) counts by connection address, and is checked before the upload is read. Behind a reverse proxy that you run, set `TRUST_FORWARDED_FOR=1` so the address the proxy reports is used instead. Do not set it otherwise, because anyone can send that header.
- A request body over about 150 MB is refused up front.
- There is still no login, and `/export` has no size limit. Add authentication and limits before hosting it for other people.

## Tech Stack

- **Backend:** Python 3.11+, FastAPI, Uvicorn, Pydantic, Pillow, `google-genai`, `openpyxl`, `python-docx`, `python-dotenv`
- **Frontend:** Single-file HTML5, Vanilla JavaScript, and Tailwind CSS built ahead of time into `static/tailwind.css`
- **AI / OCR:** Google Gemini (`gemini-3.8-flash` by default, overridable via `GEMINI_MODEL`)

---

## Quick Start

### Prerequisites

- **Python 3.11+**
- A **Google Gemini API key**

### 1. Configure Environment Variables

Copy `.env.example` to `.env` in the project root and add your API key:

```env
GEMINI_API_KEY=your_gemini_api_key_here
```

### 2. Run the Application

#### Option A: Startup Scripts (Recommended)

- **Windows (PowerShell):**
  ```powershell
  .\app_script\windows\start_server.ps1
  ```
  *(Or double-click `app_script\windows\start_server.bat`.)*
- **Linux / macOS:**
  ```bash
  bash app_script/linux_mac/install_requirements.sh
  bash app_script/linux_mac/start_server.sh
  ```

The startup scripts automatically create `.venv`, install `requirements.txt`, copy `.env.example` to `.env` if missing, open `http://127.0.0.1:8000` in your browser, and start the FastAPI server.

#### Option B: Manual Setup

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
uvicorn main:app --reload --host 127.0.0.1 --port 8000
```

Then open `http://127.0.0.1:8000` in your browser.

---

## Project Structure

```text
├── main.py                      # The web app: routes and upload limits
├── extractor/                   # Backend logic, one job per file
│   ├── config.py                # Limits, model name, timeouts
│   ├── schemas.py               # Data shapes shared by the app
│   ├── limits.py                # Per-client rate limit
│   ├── text.py                  # Name and text cleaning
│   ├── images.py                # Image checks and resizing
│   ├── extraction.py            # Gemini call, retries, error messages
│   ├── merging.py               # Joining pages; putting a replaced page back
│   └── exporters.py             # .xlsx and .docx builders
├── tailwind.config.js           # Tailwind theme (colours, fonts) and which files to scan
├── tools/build_css.py           # Builds static/tailwind.css
├── requirements.txt             # Python dependencies
├── requirements-dev.txt         # Test dependencies
├── tests/                       # Backend tests (pytest)
├── .env.example                 # Environment variable template (GEMINI_API_KEY)
├── static/
│   ├── index.html               # Page markup
│   ├── app.css                  # Fonts and custom styles
│   ├── input.css                # Tailwind build input
│   ├── tailwind.css             # Built styles (committed; do not edit by hand)
│   ├── app-*.js                 # UI code by job: state, queue, extract, preview, editors, export, utils
├── app_script/
│   ├── windows/                 # Windows install & startup scripts (.ps1, .bat)
│   └── linux_mac/               # Linux/macOS install & startup scripts (.sh)
└── docs/
    ├── SETUP.md                 # Detailed setup & troubleshooting guide
    └── IMPLEMENTATION.md        # Technical specification & architecture
```

---

## Changing the Page's Styling

The page uses Tailwind classes, built into `static/tailwind.css` ahead of time, so the app needs no build tool to run. If you add or change classes in `static/index.html` or `static/app-*.js`, or edit `tailwind.config.js`:

- The start scripts rebuild the styles for you at launch (quietly skipped when offline). The first rebuild downloads the Tailwind program once into `.tools/` and checks its checksum.
- Or run it yourself: `python tools/build_css.py`.
- Commit the updated `static/tailwind.css`. CI fails if it is out of date.

---

## API Endpoints

| Method | Path | Description |
| :--- | :--- | :--- |
| `GET` | `/` | Serves the web UI (`static/index.html`) |
| `POST` | `/extract` | Accepts `files` (1–15 images, max 10 MB each) and `mode` (`auto`, `excel`, `word`); returns `MergedDocumentPayload` JSON |
| `POST` | `/replace-page` | Accepts `file` (one image), `page_index` (a failed page, counted from 0) and `document` (the current `MergedDocumentPayload` as a JSON file); returns the updated document. Counts towards the rate limit |
| `POST` | `/export` | Accepts `MergedDocumentPayload` JSON and streams a generated `.xlsx` or `.docx` file |

---

## Running Tests

Dependencies are pinned in `requirements.txt` to the versions the app was tested with. To upgrade one, change it there and run the tests. The start scripts reinstall automatically when that file changes, and tests also run on GitHub for every push (`.github/workflows/tests.yml`).

```bash
pip install -r requirements-dev.txt
pytest
```

The tests need no Gemini key or network access.

---

## Documentation

- [Setup & Troubleshooting Guide](docs/SETUP.md)
- [Implementation & Technical Specification](docs/IMPLEMENTATION.md)

## Licence

MIT. See `LICENSE`.
