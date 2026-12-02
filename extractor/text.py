"""Cleaning of names and text before they reach files or sheet tabs."""

import re
from typing import Any

INVALID_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]]")
SLUG_UNSAFE_RE = re.compile(r"[^a-zA-Z0-9_-]+")


def _sanitize_filename(name: str, fallback: str = "extracted_document") -> str:
    cleaned = SLUG_UNSAFE_RE.sub("_", name.strip()).strip("_-")
    return cleaned[:80] if cleaned else fallback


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


# Characters XML 1.0 cannot hold; they make Excel and Word files fail to save or open.
_XML_ILLEGAL = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


def _xml_safe(value: Any) -> Any:
    return _XML_ILLEGAL.sub("", value) if isinstance(value, str) else value
