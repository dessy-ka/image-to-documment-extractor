"""Per-client request rate limiting."""

import os
import time
from collections import defaultdict

from fastapi import HTTPException, Request

from extractor.config import RATE_LIMIT_REQUESTS, RATE_LIMIT_WINDOW_SECONDS

_rate_limit_store: dict[str, list[float]] = defaultdict(list)


def _get_client_ip(request: Request) -> str:
    """The connection's address. X-Forwarded-For is anyone's to set, so it is only
    believed when TRUST_FORWARDED_FOR=1 because a proxy you run sets it."""
    if os.environ.get("TRUST_FORWARDED_FOR") == "1":
        forwarded = request.headers.get("x-forwarded-for")
        if forwarded:
            return forwarded.split(",")[-1].strip()  # the address the proxy saw
    return request.client.host if request.client else "unknown"


def _check_rate_limit(request: Request) -> None:
    ip = _get_client_ip(request)
    now = time.monotonic()
    cutoff = now - RATE_LIMIT_WINDOW_SECONDS
    for key in [k for k, v in _rate_limit_store.items() if not v or v[-1] <= cutoff]:
        del _rate_limit_store[key]  # forget clients that have gone quiet
    recent = [ts for ts in _rate_limit_store[ip] if ts > cutoff]
    if len(recent) >= RATE_LIMIT_REQUESTS:
        _rate_limit_store[ip] = recent
        raise HTTPException(
            status_code=429,
            detail=(
                f"Rate limit exceeded ({RATE_LIMIT_REQUESTS} requests per "
                f"{RATE_LIMIT_WINDOW_SECONDS}s). Please wait and try again."
            ),
        )
    recent.append(now)
    _rate_limit_store[ip] = recent
