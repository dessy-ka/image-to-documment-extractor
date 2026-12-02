"""Checks that extracted data is neither changed nor dropped without notice.

Run with:  pip install -r requirements-dev.txt  &&  pytest
No Gemini key or network access is needed.
"""

import io

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook
from PIL import Image

import main
from extractor import exporters, extraction, limits, merging
from extractor.schemas import MergedDocumentPayload, PageExtractionResult, ProseBlock


def table_page(headers, rows, **extra):
    return PageExtractionResult(layout_type="tabular", headers=headers, rows=rows, **extra)


def prose_page(blocks, **extra):
    return PageExtractionResult(layout_type="prose", blocks=blocks, **extra)


def merge(*pages):
    return merging._merge_excel_pages(list(enumerate(pages)))


def as_dict(sheets):
    return {s.sheet_name: (s.headers, s.rows) for s in sheets}


def all_text(sheets):
    return [c for s in sheets for row in [s.headers, *s.rows] for c in row]


# -- number conversion -------------------------------------------------------


@pytest.mark.parametrize(
    "raw, value, number_format",
    [
        ("12", 12, None),
        ("2026", 2026, None),
        ("0", 0, None),
        ("-45", -45, None),
        ("1,250", 1250, "#,##0"),
        ("1,234,567", 1234567, "#,##0"),
        ("1,250.00", 1250.0, "#,##0.00"),
        ("0.5", 0.5, "#,##0.00"),
        (".75", 0.75, "#,##0.00"),
        ("1.250", 1.25, "#,##0.000"),
        ("GHS 1,250.005", 1250.005, "#,##0.000"),
        ("GHS 1,250.00", 1250.0, "#,##0.00"),
        ("ghs1250", 1250.0, "#,##0.00"),
        ("GH₵ 1,250.00", 1250.0, "#,##0.00"),
        ("GH¢50", 50.0, "#,##0.00"),
        ("1,250.00 GHS", 1250.0, "#,##0.00"),
        ("₵20", 20.0, "#,##0.00"),
        ("$0.99", 0.99, "#,##0.00"),
        ("€ 7", 7.0, "#,##0.00"),
        ("£3.50", 3.5, "#,##0.00"),
        ("-$5", -5.0, "#,##0.00"),
        ("$-5", -5.0, "#,##0.00"),
        ("(1,200.00)", -1200.0, "#,##0.00"),
        ("($1,200.00)", -1200.0, "#,##0.00"),
        ("$(1,200.00)", -1200.0, "#,##0.00"),
        ("(500)", -500, None),
        ("123456789012.50", 123456789012.5, "#,##0.00"),
    ],
)
def test_clear_numbers_are_converted(raw, value, number_format):
    parsed, fmt = exporters._parse_numeric_cell(raw)
    assert (parsed, fmt) == (value, number_format)
    assert isinstance(parsed, (int, float))


@pytest.mark.parametrize(
    "raw",
    [
        "1.250,00",  # decimal comma
        "12,50",
        "1,2,3",  # a list, not a number
        "1,25,000",
        "12 15",  # two values
        "10 000",
        "00412",  # leading zeros mean a code
        "007.50",
        "-007",
        "$007",
        "0,500",
        "0244123456",
        "+233244123456",
        "233244123456",  # long identifier
        "1234567890123456789",  # beyond Excel's 15 digits
        "1,234,567,890,123,456",
        "0.1234567890123456",
        "(2026)",  # a year in brackets
        "(1)",  # a list or footnote marker
        "(-5)",
        "(500",
        "GHS 5 GHS",
        "$",
        "-",
        "50%",
        "26/11/2026",
        "1e5",
        "5.",
        "١٢",
        "N/A",
    ],
)
def test_doubtful_values_stay_as_written(raw):
    assert exporters._parse_numeric_cell(raw) == (raw, None)


# -- no cell is cut off ------------------------------------------------------


def test_extra_cells_widen_the_table():
    [sheet] = merge(table_page(["Name", "Qty"], [["Ink", "4", "500.00"], ["Pen", "1"]]))
    assert sheet.headers == ["Name", "Qty", "Column_3"]
    assert sheet.rows == [["Ink", "4", "500.00"], ["Pen", "1", ""]]


def test_blank_trailing_cells_do_not_add_columns():
    [sheet] = merge(table_page(["Name", "Qty"], [["Ink", "4", "", " "]]))
    assert sheet.headers == ["Name", "Qty"]
    assert sheet.rows == [["Ink", "4"]]


def test_widening_a_later_page_pads_earlier_rows():
    [sheet] = merge(
        table_page(["Name", "Qty"], [["Ink", "4"]]),
        table_page(["Name", "Qty"], [["Name", "Qty"], ["Pen", "1", "extra"]]),
        table_page(["Name", "Qty"], [["Pad", "2"]]),
    )
    assert sheet.headers == ["Name", "Qty", "Column_3"]
    assert sheet.rows == [["Ink", "4", ""], ["Pen", "1", "extra"], ["Pad", "2", ""]]


def test_embedded_table_keeps_extra_cells():
    block = ProseBlock(kind="table", table_headers=["Day"], table_rows=[["Mon", "09:00"]])
    [sheet] = merge(prose_page([block]))
    assert sheet.rows == [["Mon", "09:00"]]
    assert sheet.headers == ["Day", "Column_2"]


# -- continuation pages ------------------------------------------------------


def test_page_without_headings_continues_the_previous_table():
    [sheet] = merge(
        table_page(["Date", "Amount"], [["01/03", "5"]]),
        table_page([], [["02/03", "6"]]),
        table_page(["", ""], [["03/03", ""]]),
    )
    assert sheet.rows == [["01/03", "5"], ["02/03", "6"], ["03/03", ""]]


def test_continuation_joins_the_most_recent_table_not_the_first():
    sheets = merge(
        table_page(["A", "B"], [["a", "b"]]),
        table_page(["C", "D"], [["c", "d"]]),
        table_page([], [["e", "f"]]),
    )
    assert as_dict(sheets)["Extracted_Records"][1] == [["a", "b"]]
    assert as_dict(sheets)["Page_2"][1] == [["c", "d"], ["e", "f"]]


def test_continuation_with_another_column_count_gets_its_own_sheet():
    sheets = merge(table_page(["A", "B"], [["a", "b"]]), table_page([], [["x", "y", "z"]]))
    assert [s.sheet_name for s in sheets] == ["Extracted_Records", "Page_2"]
    assert sheets[1].rows == [["x", "y", "z"]]


# -- text outside tables -----------------------------------------------------


def test_text_outside_a_table_goes_to_a_notes_sheet():
    sheets = merge(
        table_page(["Item"], [["Ink"]], notes=["ACME LTD", " ", "Total: 500.00"]),
        table_page(["Item"], [["Pen"]], notes=["Signed: K."]),
    )
    assert [s.sheet_name for s in sheets] == ["Extracted_Records", "Page_Notes"]
    assert sheets[0].rows == [["Ink"], ["Pen"]]
    assert sheets[1].rows == [["1", "ACME LTD"], ["1", "Total: 500.00"], ["2", "Signed: K."]]


def test_a_page_with_only_notes_is_kept():
    [sheet] = merge(table_page([], [], notes=["Closed for stock taking"]))
    assert sheet.rows == [["1", "Closed for stock taking"]]


def test_content_is_kept_when_the_layout_label_does_not_match():
    prose_with_rows = PageExtractionResult(layout_type="prose", headers=["H"], rows=[["r1"]])
    tabular_with_blocks = PageExtractionResult(
        layout_type="tabular",
        headers=["H"],
        rows=[["r2"]],
        blocks=[ProseBlock(kind="single", text="footer text")],
    )
    text = all_text(merge(prose_with_rows, tabular_with_blocks))
    assert {"r1", "r2", "footer text"} <= set(text)


def test_sheet_names_are_unique():
    page = PageExtractionResult(
        layout_type="tabular",
        headers=["C"],
        rows=[["c"]],
        blocks=[ProseBlock(kind="table", table_headers=["D"], table_rows=[["d"]])],
    )
    names = [s.sheet_name for s in merge(table_page(["A"], [["a"]]), page)]
    assert len(names) == len(set(names)) == 3


def test_word_output_keeps_notes_tables_and_blocks():
    page = PageExtractionResult(
        layout_type="tabular",
        notes=["Title"],
        headers=["H"],
        rows=[["r"]],
        blocks=[ProseBlock(kind="single", text="after")],
    )
    [blocks] = merging._merge_word_pages([(0, page)])
    assert [(b.kind, b.text) for b in blocks] == [("single", "Title"), ("table", ""), ("single", "after")]
    assert blocks[1].table_rows == [["r"]]


# -- formulas ----------------------------------------------------------------


def test_scanned_text_never_becomes_a_formula_or_error_value():
    payload = MergedDocumentPayload(
        output_format="excel",
        filename="t",
        pages_processed=1,
        sheets=[
            {
                "sheet_name": "S",
                "headers": ["=1+1", "#REF!"],
                "rows": [['=HYPERLINK("http://example.com","x")', "#N/A"], ["= total", "7"]],
            }
        ],
    )
    ws = load_workbook(io.BytesIO(main.build_excel(payload).getvalue()))["S"]
    cells = [c for row in ws.iter_rows() for c in row]
    assert [c.value for c in cells[:5]] == [
        "=1+1",
        "#REF!",
        '=HYPERLINK("http://example.com","x")',
        "#N/A",
        "= total",
    ]
    assert all(c.data_type == "s" for c in cells[:5])
    assert cells[5].value == 7 and cells[5].data_type == "n"


# -- pages with nothing usable ----------------------------------------------


@pytest.fixture
def post(monkeypatch):
    """POST /extract with Gemini replaced by the given page results."""
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    limits._rate_limit_store.clear()

    def run(*results, mode="auto"):
        async def fake(client, semaphore, page_index, filename, image_bytes, chosen_mode):
            return results[page_index]

        monkeypatch.setattr(main, "_extract_single_page", fake)
        png = io.BytesIO()
        Image.new("RGB", (20, 20), "white").save(png, "PNG")
        files = [("files", (f"p{i}.png", png.getvalue(), "image/png")) for i in range(len(results))]
        return TestClient(main.app).post("/extract", files=files, data={"mode": mode})

    return run


def test_empty_and_unreadable_pages_are_reported(post):
    response = post(
        table_page(["A"], [["a"]]),
        table_page([], [["", " "]]),
        table_page(["A"], [["guess"]], is_readable=False, unreadable_reason="too blurry."),
        prose_page([ProseBlock(kind="single", text="  ")]),
    )
    body = response.json()
    assert response.status_code == 200
    assert body["pages_processed"] == 1
    assert [(f["page_index"], f["reason"]) for f in body["failed_pages"]] == [
        (1, "No text was found on this page."),
        (2, "The page could not be read: too blurry."),
        (3, "No text was found on this page."),
    ]
    assert "guess" not in str(body["sheets"])


def test_unusable_pages_do_not_vote_on_the_format(post):
    response = post(prose_page([ProseBlock(kind="single", text="Dear all")]), table_page([], []), table_page([], []))
    assert response.json()["output_format"] == "word"


def test_batch_with_nothing_usable_is_an_error(post):
    response = post(table_page([], []), table_page([], [], is_readable=False))
    assert response.status_code == 422
    assert len(response.json()["detail"]["failed_pages"]) == 2


@pytest.mark.parametrize(
    "page",
    [
        table_page(["Name"], []),  # a blank form still has headings
        table_page([], [], notes=["a note"]),
        prose_page([ProseBlock(kind="split_row", right_text="26 Nov")]),
        prose_page([ProseBlock(kind="table", table_rows=[["x"]])]),
    ],
)
def test_pages_with_any_text_are_accepted(page):
    assert merging._page_problem(page) is None


@pytest.mark.parametrize("mode", ["auto", "excel", "word"])
def test_prompt_asks_the_model_to_flag_unreadable_pages(mode):
    prompt = extraction._build_extraction_prompt(mode)
    assert "is_readable" in prompt and "notes" in prompt


# -- edge cases --------------------------------------------------------------


@pytest.mark.parametrize(
    "headers, row",
    [([], ["02", "6", ""]), (["", ""], ["02", "6", " "])],
)
def test_continuation_ignores_blank_cells_past_the_last_column(headers, row):
    [sheet] = merge(table_page(["Date", "Amt"], [["01", "5"]]), table_page(headers, [row]))
    assert sheet.headers == ["Date", "Amt"]
    assert sheet.rows == [["01", "5"], ["02", "6"]]


def test_continuation_follows_a_table_inside_a_letter():
    staff = ProseBlock(kind="table", table_headers=["Staff", "Role"], table_rows=[["Ada", "Clerk"]])
    sheets = merge(
        table_page(["Date", "Amt"], [["01", "5"]]),
        prose_page([staff]),
        table_page([], [["Ben", "Driver"]]),
    )
    assert sheets[0].rows == [["01", "5"]]
    assert sheets[1].rows == [["Ada", "Clerk"], ["Ben", "Driver"]]


def test_unheaded_embedded_table_is_not_matched_by_generated_names():
    loose = ProseBlock(kind="table", table_rows=[["Ben", "Driver"]])
    sheets = merge(
        table_page([], [["01", "5"]]),
        table_page(["Staff", "Role"], [["Ada", "Clerk"]]),
        prose_page([loose]),
    )
    assert [s.rows for s in sheets] == [[["01", "5"]], [["Ada", "Clerk"]], [["Ben", "Driver"]]]


@pytest.mark.parametrize("prose_first", [False, True])
def test_embedded_table_with_an_extra_cell_still_merges(prose_first):
    pages = [
        table_page(["Date", "Amt"], [["01", "5"]]),
        prose_page([ProseBlock(kind="table", table_headers=["Date", "Amt"], table_rows=[["02", "6", "late"]])]),
    ]
    if prose_first:
        pages.reverse()
    [sheet] = merge(*pages)
    assert sheet.headers == ["Date", "Amt", "Column_3"]
    assert sorted(sheet.rows) == [["01", "5", ""], ["02", "6", "late"]]


@pytest.mark.parametrize("layout", ["tabular", "prose"])
def test_a_table_returned_twice_is_written_once(layout):
    page = PageExtractionResult(
        layout_type=layout,
        headers=["Item"],
        rows=[["Ink"]],
        blocks=[ProseBlock(kind="table", table_headers=["Item"], table_rows=[["Ink"]])],
    )
    [sheet] = merge(page)
    assert sheet.rows == [["Ink"]]
    [blocks] = merging._merge_word_pages([(0, page)])
    assert [b.kind for b in blocks] == ["table"]


@pytest.mark.parametrize(
    "block, expected_kind",
    [
        (ProseBlock(kind="single", left_text="Total 500"), "split_row"),
        (ProseBlock(kind="split_row", text="Total 500"), "single"),
        (ProseBlock(kind="table", text="Total 500"), "single"),
    ],
)
def test_text_in_the_wrong_block_field_is_kept(block, expected_kind):
    assert "Total 500" in all_text(merge(prose_page([block])))
    [blocks] = merging._merge_word_pages([(0, prose_page([block]))])
    assert [b.kind for b in blocks] == [expected_kind]


def test_notes_are_exported_as_written():
    notes = ["GHS 500.00", "(250)", "2,024", "=total"]
    payload = MergedDocumentPayload(
        output_format="excel",
        filename="t",
        pages_processed=1,
        sheets=merge(table_page(["I"], [["x"]], notes=notes)),
    )
    ws = load_workbook(io.BytesIO(main.build_excel(payload).getvalue()))["Page_Notes"]
    assert [ws.cell(row, 2).value for row in range(2, 6)] == notes
    assert ws.cell(2, 1).value == 1
