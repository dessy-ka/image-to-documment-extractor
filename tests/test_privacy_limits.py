"""Rate limit, upload cap and .env handling."""

import io
import os
import subprocess
import sys
from pathlib import Path

import pytest
from fastapi.testclient import TestClient
from PIL import Image

import main
from extractor import config, limits


@pytest.fixture(autouse=True)
def fresh(monkeypatch):
    monkeypatch.setenv("GEMINI_API_KEY", "k")
    monkeypatch.delenv("TRUST_FORWARDED_FOR", raising=False)
    limits._rate_limit_store.clear()


def png():
    buf = io.BytesIO()
    Image.new("RGB", (8, 8)).save(buf, "PNG")
    return buf.getvalue()


def post(client, headers=None, **kw):
    return client.post(
        "/extract", files=[("files", ("a.png", png(), "image/png"))], headers=headers or {}, **kw
    )


def test_changing_forwarded_for_does_not_dodge_the_limit(monkeypatch):
    async def fake(*a, **k):
        raise RuntimeError("x")

    monkeypatch.setattr(main, "_extract_single_page", fake)
    client = TestClient(main.app)
    codes = [post(client, {"X-Forwarded-For": f"10.0.0.{i}"}).status_code for i in range(20)]
    assert codes.count(429) == 20 - config.RATE_LIMIT_REQUESTS


def test_forwarded_for_is_used_when_a_proxy_is_trusted(monkeypatch):
    monkeypatch.setenv("TRUST_FORWARDED_FOR", "1")

    async def fake(*a, **k):
        raise RuntimeError("x")

    monkeypatch.setattr(main, "_extract_single_page", fake)
    client = TestClient(main.app)
    codes = [post(client, {"X-Forwarded-For": f"9.9.9.9, 10.0.0.{i}"}).status_code for i in range(20)]
    assert 429 not in codes


def test_limit_applies_before_the_body_is_read():
    client = TestClient(main.app)
    limits._rate_limit_store["testclient"] = [__import__("time").monotonic()] * config.RATE_LIMIT_REQUESTS
    response = client.post("/extract", content=b"not even a form", headers={"content-type": "multipart/form-data; boundary=x"})
    assert response.status_code == 429


def test_oversized_request_is_refused_up_front():
    client = TestClient(main.app)
    response = client.post(
        "/extract", content=b"x", headers={"content-length": str(main.MAX_BODY_BYTES + 1)}
    )
    assert response.status_code == 413


def test_quiet_clients_are_forgotten(monkeypatch):
    limits._rate_limit_store["old"] = [1.0]
    monkeypatch.setattr(limits.time, "monotonic", lambda: 10_000.0)

    class R:
        headers = {}
        client = type("C", (), {"host": "new"})()

    limits._check_rate_limit(R())
    assert "old" not in limits._rate_limit_store


def test_uploads_stay_in_memory():
    from starlette.formparsers import MultiPartParser

    assert MultiPartParser.spool_max_size > config.MAX_FILE_SIZE_BYTES


def test_shell_key_beats_the_env_file():
    env_file = Path(main.__file__).parent / ".env"
    if env_file.exists():
        pytest.skip("a real .env is present; not touching it")
    env_file.write_text("GEMINI_API_KEY=your_gemini_api_key_here\n")
    try:
        out = subprocess.run(
            [sys.executable, "-c", "import os, main; print(os.environ['GEMINI_API_KEY'])"],
            cwd=env_file.parent,
            env={**os.environ, "GEMINI_API_KEY": "real-key", "PYTHONPATH": str(env_file.parent)},
            capture_output=True,
            text=True,
        )
    finally:
        env_file.unlink()
    assert out.stdout.strip() == "real-key", out.stderr
