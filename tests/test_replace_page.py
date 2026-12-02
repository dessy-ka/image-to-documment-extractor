"""Checks that a replaced page goes back where it belongs, and that edits survive.

No Gemini key or network access is needed.
"""

import io
import json

import pytest
from docx import Document
from fastapi.testclient import TestClient
from PIL import Image
from test_data_integrity import prose_page, table_page

import main
from extractor import limits
from extractor.schemas import ProseBlock

HEAD = ["Name", "Qty"]


def _png():
    buf = io.BytesIO()
    Image.new("RGB", (20, 20), "white").save(buf, "PNG")
    return buf.getvalue()


@pytest.fixture
def api(monkeypatch):
    """A client whose "model" answers with whatever `api.results` holds, by page."""
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    limits._rate_limit_store.clear()

    class Api:
        client = TestClient(main.app)
        results: dict = {}

        def extract(self, results, mode="auto"):
            self.results = dict(enumerate(results))
            files = [("files", (f"p{i + 1}.png", _png(), "image/png")) for i in self.results]
            return self.client.post("/extract", files=files, data={"mode": mode})

        def replace(self, document, page_index, result, image=None):
            self.results = {page_index: result}
            return self.client.post(
                "/replace-page",
                files={
                    "file": ("again.png", _png() if image is None else image, "image/png"),
                    "document": ("document.json", json.dumps(document), "application/json"),
                },
                data={"page_index": str(page_index)},
            )

    helper = Api()

    async def fake(client, semaphore, page_index, filename, image_bytes, mode):
        result = helper.results[page_index]
        if isinstance(result, Exception):
            raise result
        return result

    monkeypatch.setattr(main, "_extract_single_page", fake)
    return helper


def names(document):
    return [sheet["sheet_name"] for sheet in document["sheets"]]


def sheet(document, name):
    return next(s for s in document["sheets"] if s["sheet_name"] == name)


def content(document):
    return [(s["sheet_name"], s["headers"], s["rows"]) for s in document["sheets"]]


FAIL = RuntimeError("model unavailable")


# -- Word --------------------------------------------------------------------


def letter(text):
    return prose_page([ProseBlock(kind="single", text=text)])


def texts(document):
    return [[block["text"] for block in page] for page in document["pages"]]


@pytest.mark.parametrize("missing", [0, 1, 2])
def test_word_page_goes_back_in_page_order(api, missing):
    pages = [letter("one"), letter("two"), letter("three")]
    first = [FAIL if i == missing else page for i, page in enumerate(pages)]
    document = api.extract(first, "word").json()
    assert document["page_numbers"] == [i + 1 for i in range(3) if i != missing]

    done = api.replace(document, missing, pages[missing]).json()
    assert texts(done) == [["one"], ["two"], ["three"]]
    assert done["page_numbers"] == [1, 2, 3]
    assert done["failed_pages"] == []
    assert done["pages_processed"] == 3


def test_word_edits_survive_a_replacement(api):
    document = api.extract([letter("one"), FAIL], "word").json()
    document["pages"][0][0]["text"] = "one, corrected by hand"
    document["filename"] = "my_name"
    done = api.replace(document, 1, letter("two")).json()
    assert texts(done) == [["one, corrected by hand"], ["two"]]
    assert done["filename"] == "my_name"


def test_two_failed_pages_can_be_replaced_in_any_order(api):
    document = api.extract([letter("one"), FAIL, FAIL, letter("four")], "word").json()
    document = api.replace(document, 2, letter("three")).json()
    assert [e["page_index"] for e in document["failed_pages"]] == [1]
    document = api.replace(document, 1, letter("two")).json()
    assert texts(document) == [["one"], ["two"], ["three"], ["four"]]


# -- Excel -------------------------------------------------------------------


def whole(api, pages):
    return api.extract(pages, "excel").json()


def replaced(api, pages, missing, document=None):
    """Extract with some pages failing, then replace them one at a time."""
    document = whole(api, [FAIL if i in missing else p for i, p in enumerate(pages)])
    for i in missing:
        response = api.replace(document, i, pages[i])
        assert response.status_code == 200, response.text
        document = response.json()
    return document


THREE = [
    table_page(HEAD, [["a", "1"]], notes=["note one"]),
    table_page(HEAD, [["b", "2"]], notes=["note two"]),
    table_page(HEAD, [["c", "3"]], notes=["note three"]),
]


@pytest.mark.parametrize("missing", [[0], [1], [2], [0, 1], [2, 0]])
def test_excel_rows_and_notes_return_in_page_order(api, missing):
    done = replaced(api, THREE, missing)
    assert content(done) == content(whole(api, THREE))
    assert names(done) == ["Extracted_Records", "Page_Notes"]
    assert done["pages_processed"] == 3


MIXED = {
    "continuations after a headed first page": [
        table_page(HEAD, [["a", "1"]]),
        table_page([], [["b", "2"]]),
        table_page([], [["c", "3"]]),
    ],
    "two different tables": [
        table_page(HEAD, [["a", "1"]]),
        table_page(["Date", "Amount", "By"], [["01", "5", "x"]]),
        table_page([], [["02", "6", "y"]]),
        table_page(HEAD, [["d", "4"]]),
    ],
    "second table of the same width": [
        table_page(HEAD, [["a", "1"]]),
        table_page(["Date", "Amount"], [["01", "5"]]),
        table_page([], [["02", "6"]]),
    ],
    "repeated header row and extra cell": [
        table_page(HEAD, [["a", "1"]]),
        table_page(HEAD, [HEAD, ["b", "2", "late"]]),
        table_page([], [["Name", "Qty"], ["c", "3"]]),
    ],
    "letter between tables": [
        table_page(HEAD, [["a", "1"]]),
        prose_page([ProseBlock(kind="single", text="Dear team")]),
        table_page(HEAD, [["c", "3"]]),
    ],
    "letter holding a table": [
        table_page(HEAD, [["a", "1"]]),
        prose_page(
            [
                ProseBlock(kind="single", text="Staff"),
                ProseBlock(kind="table", table_headers=["Staff", "Role"], table_rows=[["Ada", "Clerk"]]),
            ]
        ),
        table_page([], [["Ben", "Driver"]]),
    ],
    "notes only on the failed page": [
        table_page(HEAD, [["a", "1"]]),
        table_page([], [], notes=["Signed"]),
        table_page([], [["c", "3"]]),
    ],
}


@pytest.mark.parametrize("pages", MIXED.values(), ids=MIXED.keys())
def test_replacing_any_page_matches_a_clean_extraction(api, pages):
    """Whichever page failed, the result is the same as if it had worked first time."""
    expected = content(whole(api, pages))
    for missing in range(len(pages)):
        done = replaced(api, pages, [missing])
        assert content(done) == expected, f"page {missing + 1}"


def test_a_continued_table_keeps_its_printed_width(api):
    """A wider continuation page must not stop a narrower one from following."""
    pages = [
        table_page(HEAD, [["a", "1"]]),
        table_page([], [["b", "2", "late"]]),
        table_page(HEAD, [["x", "9", "wide"]]),
        table_page([], [["c", "3", "more"]]),
        table_page([], [["d", "4"]]),
    ]
    sheets = whole(api, pages)["sheets"]
    assert [r[0] for r in sheets[0]["rows"]][-2:] == ["c", "d"]


def test_replaced_first_page_takes_over_unheaded_continuations(api):
    pages = [
        table_page(HEAD, [["a", "1"]]),
        table_page([], [["b", "2"]]),
        table_page([], [["c", "3"]]),
    ]
    done = replaced(api, pages, [0])
    assert content(done) == [
        ("Extracted_Records", HEAD, [["a", "1"], ["b", "2"], ["c", "3"]])
    ]


def test_excel_edits_survive_a_replacement(api):
    document = whole(api, [THREE[0], FAIL, THREE[2]])
    main_sheet = sheet(document, "Extracted_Records")
    main_sheet["headers"] = ["Full name", "Qty"]  # renamed by hand
    main_sheet["rows"][0] = ["a (checked)", "10"]
    main_sheet["rows"].append(["added by hand", "0"])
    main_sheet["row_pages"].append(3)
    done = api.replace(document, 1, THREE[1]).json()
    assert names(done) == ["Extracted_Records", "Page_Notes"]
    assert sheet(done, "Extracted_Records")["headers"] == ["Full name", "Qty"]
    assert sheet(done, "Extracted_Records")["rows"] == [
        ["a (checked)", "10"],
        ["b", "2"],
        ["c", "3"],
        ["added by hand", "0"],
    ]


def test_a_column_added_by_hand_is_kept(api):
    document = whole(api, [THREE[0], FAIL])
    main_sheet = sheet(document, "Extracted_Records")
    main_sheet["headers"].append("Checked")
    main_sheet["rows"][0].append("yes")
    done = api.replace(document, 1, THREE[1]).json()
    assert sheet(done, "Extracted_Records")["rows"] == [["a", "1", "yes"], ["b", "2", ""]]


def test_a_stale_row_page_list_loses_nothing(api):
    document = whole(api, [THREE[0], FAIL, THREE[2]])
    for entry in document["sheets"]:
        entry["row_pages"] = []
    done = api.replace(document, 1, THREE[1]).json()
    assert sorted(r[0] for r in sheet(done, "Extracted_Records")["rows"]) == ["a", "b", "c"]


def test_replaced_document_exports(api):
    done = replaced(api, THREE, [1])
    assert api.client.post("/export", json=done).status_code == 200


# -- failures leave things as they were --------------------------------------


@pytest.mark.parametrize(
    "result, reason",
    [
        (RuntimeError("still broken"), "still broken"),
        (table_page([], []), "No text was found"),
        (table_page([], [], is_readable=False, unreadable_reason="too dark"), "too dark"),
    ],
)
def test_failed_replacement_gives_the_reason(api, result, reason):
    document = whole(api, [THREE[0], FAIL])
    response = api.replace(document, 1, result)
    assert response.status_code == 422
    assert reason in response.json()["detail"]


def test_replacement_rejects_a_bad_image(api):
    document = whole(api, [THREE[0], FAIL])
    response = api.replace(document, 1, THREE[1], image=b"not an image")
    assert response.status_code == 422
    assert "not a valid" in response.json()["detail"]


def test_only_a_failed_page_can_be_replaced(api):
    document = whole(api, [THREE[0], FAIL])
    assert api.replace(document, 0, THREE[0]).status_code == 400


def test_replacement_rejects_a_damaged_document(api):
    response = api.replace({"nonsense": True}, 0, THREE[0])
    assert response.status_code == 422
    assert isinstance(response.json()["detail"], str)


def test_replacement_accepts_a_document_over_one_megabyte(api):
    document = whole(api, [THREE[0], FAIL])
    sheet(document, "Extracted_Records")["rows"][0][0] = "x" * 2_000_000
    assert api.replace(document, 1, THREE[1]).status_code == 200


# -- short Word table rows ---------------------------------------------------


def test_short_rows_are_padded_for_the_editor(api):
    ragged = prose_page(
        [ProseBlock(kind="table", table_headers=["Day", "Time", "Room"], table_rows=[["Friday"], ["Monday", "9"]])]
    )
    block = api.extract([ragged], "word").json()["pages"][0][0]
    assert block["table_rows"] == [["Friday", "", ""], ["Monday", "9", ""]]


def test_padding_does_not_invent_headings(api):
    ragged = prose_page([ProseBlock(kind="table", table_rows=[["a"], ["b", "c"]])])
    block = api.extract([ragged], "word").json()["pages"][0][0]
    assert block["table_headers"] == []
    assert block["table_rows"] == [["a", ""], ["b", "c"]]


def test_gaps_left_by_editing_export_as_blank_cells(api):
    payload = {
        "output_format": "word",
        "filename": "t",
        "pages_processed": 1,
        "pages": [
            [
                {
                    "kind": "table",
                    "table_headers": ["Day", None, "Room"],
                    "table_rows": [["Friday", None, "Hall"], ["Monday"]],
                }
            ]
        ],
    }
    response = api.client.post("/export", json=payload)
    assert response.status_code == 200, response.text
    table = Document(io.BytesIO(response.content)).tables[0]
    assert [[c.text for c in r.cells] for r in table.rows] == [
        ["Day", "", "Room"],
        ["Friday", "", "Hall"],
        ["Monday", "", ""],
    ]


def test_gaps_in_a_spreadsheet_export_as_blank_cells(api):
    payload = {
        "output_format": "excel",
        "filename": "t",
        "pages_processed": 1,
        "sheets": [{"sheet_name": "S", "headers": ["A", None], "rows": [[None, "x"]]}],
    }
    assert api.client.post("/export", json=payload).status_code == 200
