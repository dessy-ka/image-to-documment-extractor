"""One bad image or flaky model call must not sink the batch."""

import asyncio
import io
import time
import types as pytypes

import pytest
from docx import Document
from fastapi.testclient import TestClient
from openpyxl import load_workbook
from PIL import Image
from test_data_integrity import table_page

import main
from extractor import config, extraction, limits


def png(size=(8, 8), mode="RGB"):
    buf = io.BytesIO()
    Image.new(mode, size).save(buf, "PNG")
    return buf.getvalue()


@pytest.fixture
def client(monkeypatch):
    monkeypatch.setenv("GEMINI_API_KEY", "k")
    limits._rate_limit_store.clear()

    async def fake(client, sem, idx, name, data, mode):
        return table_page(["A"], [["x"]])

    monkeypatch.setattr(main, "_extract_single_page", fake)
    return TestClient(main.app)


def extract(client, *files):
    return client.post(
        "/extract",
        files=[("files", (n, d, "image/png")) for n, d in files],
        data={"mode": "excel"},
    )


def damaged_png():
    data = bytearray(png((64, 64)))
    data[40:60] = b"\xff" * 20  # inside the IDAT chunk
    return bytes(data)


def test_damaged_png_fails_only_that_page(client):
    body = extract(client, ("bad.png", damaged_png()), ("ok.png", png())).json()
    assert body["pages_processed"] == 1
    assert [e["filename"] for e in body["failed_pages"]] == ["bad.png"]


def test_huge_image_fails_only_that_page(client):
    huge = png((9000, 9000), "1")  # 81 megapixels, a few KB
    assert len(huge) < 100_000
    body = extract(client, ("huge.png", huge), ("ok.png", png())).json()
    assert body["pages_processed"] == 1
    assert "too large" in body["failed_pages"][0]["reason"]


@pytest.mark.filterwarnings("ignore::PIL.Image.DecompressionBombWarning")
def test_image_just_over_the_pixel_limit_is_refused(client):
    body = extract(client, ("big.png", png((6500, 6200), "1")), ("ok.png", png())).json()
    assert "too large" in body["failed_pages"][0]["reason"]


def test_one_oversized_file_fails_only_that_page(client):
    big = b"\x89PNG" + b"0" * (config.MAX_FILE_SIZE_BYTES + 10)
    response = extract(client, ("big.png", big), ("ok.png", png()))
    assert response.status_code == 200
    body = response.json()
    assert body["pages_processed"] == 1
    assert "10 MB" in body["failed_pages"][0]["reason"]


# -- control characters -----------------------------------------------------

BAD = "a\x00b\x0bc\x1fd￾e"


def test_control_characters_are_dropped_from_excel(client):
    payload = {
        "output_format": "excel", "filename": "t", "pages_processed": 1,
        "sheets": [{"sheet_name": "Da\x00ta", "headers": [BAD], "rows": [[BAD]]}],
    }
    response = client.post("/export", json=payload)
    assert response.status_code == 200
    ws = load_workbook(io.BytesIO(response.content)).worksheets[0]
    assert ws["A1"].value == ws["A2"].value == "abcde"
    assert ws.title == "Data"


def test_control_characters_are_dropped_from_word(client):
    payload = {
        "output_format": "word", "filename": "t", "pages_processed": 1,
        "pages": [[
            {"kind": "single", "text": BAD},
            {"kind": "split_row", "left_text": BAD, "right_text": BAD},
            {"kind": "table", "table_headers": [BAD], "table_rows": [[BAD]]},
        ]],
    }
    response = client.post("/export", json=payload)
    assert response.status_code == 200
    doc = Document(io.BytesIO(response.content))
    assert "abcde" in [p.text for p in doc.paragraphs]
    assert all(c.text == "abcde" for t in doc.tables for r in t.rows for c in r.cells)


# -- model calls ------------------------------------------------------------


class Busy(Exception):
    def __init__(self, code):
        self.code = code
        super().__init__(f"{code} unavailable")


def fake_client(*steps):
    """Each step is an exception to raise or a response to return."""
    calls = []

    async def generate_content(**kwargs):
        calls.append(kwargs)
        step = steps[min(len(calls), len(steps)) - 1]
        if isinstance(step, Exception):
            raise step
        return step

    client = pytypes.SimpleNamespace(
        aio=pytypes.SimpleNamespace(models=pytypes.SimpleNamespace(generate_content=generate_content))
    )
    return client, calls


def good():
    page = table_page(["A"], [["x"]])
    return pytypes.SimpleNamespace(parsed=page, text=None, candidates=[])


def run(client, monkeypatch=None):
    return asyncio.run(extraction._extract_single_page(client, asyncio.Semaphore(1), 0, "a.png", b"x", "auto"))


@pytest.fixture(autouse=True)
def quick_retries(monkeypatch):
    monkeypatch.setattr(extraction, "RETRY_DELAYS", (0, 0))


def test_temporary_errors_are_retried():
    client, calls = fake_client(Busy(503), Busy(429), good())
    assert run(client).headers == ["A"]
    assert len(calls) == 3


def test_gives_up_after_the_last_retry():
    client, calls = fake_client(Busy(503))
    with pytest.raises(Busy):
        run(client)
    assert len(calls) == 3


@pytest.mark.parametrize("code", [400, 401, 403, 404])
def test_permanent_errors_are_not_retried(code):
    client, calls = fake_client(Busy(code))
    with pytest.raises(Busy):
        run(client)
    assert len(calls) == 1


def test_timeouts_are_retried():
    class ReadTimeout(Exception):
        pass

    client, calls = fake_client(ReadTimeout("slow"), good())
    run(client)
    assert len(calls) == 2


def test_a_timeout_is_set_on_the_client():
    assert config.GEMINI_TIMEOUT_SECONDS > 0


def test_temperature_is_not_sent():
    client, calls = fake_client(good())
    run(client)
    assert getattr(calls[0]["config"], "temperature", None) is None


def test_cut_off_reply_is_explained():
    reply = pytypes.SimpleNamespace(
        parsed=None, text='{"layout_type": "tab', candidates=[pytypes.SimpleNamespace(finish_reason="STOP")]
    )
    client, _ = fake_client(reply)
    with pytest.raises(ValueError, match="could not be read"):
        run(client)


def test_max_tokens_is_explained():
    reply = pytypes.SimpleNamespace(
        parsed=None, text="{}", candidates=[pytypes.SimpleNamespace(finish_reason="FinishReason.MAX_TOKENS")]
    )
    client, _ = fake_client(reply)
    with pytest.raises(ValueError, match="too much text"):
        run(client)


# -- the server stays responsive -------------------------------------------


def test_export_does_not_block_the_event_loop(client, monkeypatch):
    def slow(payload):
        time.sleep(0.4)
        return io.BytesIO(b"x")

    monkeypatch.setattr(main, "build_excel", slow)

    async def scenario():
        import httpx

        transport = httpx.ASGITransport(app=main.app)
        async with httpx.AsyncClient(transport=transport, base_url="http://t") as c:
            payload = {"output_format": "excel", "filename": "t", "pages_processed": 1,
                       "sheets": [{"sheet_name": "S", "headers": ["a"], "rows": []}]}
            export = asyncio.create_task(c.post("/export", json=payload))
            await asyncio.sleep(0.05)
            start = time.monotonic()
            await c.get("/")
            quick = time.monotonic() - start
            await export
            return quick

    assert asyncio.run(scenario()) < 0.3
