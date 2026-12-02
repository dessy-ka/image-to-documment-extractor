"""Settings shared by the app: limits, model name and timeouts."""

import logging
import os

from dotenv import load_dotenv
from PIL import Image
from starlette.formparsers import MultiPartParser

load_dotenv()  # a key already set in the shell wins over .env
logger = logging.getLogger("uvicorn.error")

MAX_BATCH_SIZE = 15
MAX_FILE_SIZE_BYTES = 10 * 1024 * 1024  # 10 MB per image
# Starlette writes uploads over 1 MB to a temporary file; keep a whole image in memory.
MultiPartParser.spool_max_size = MAX_FILE_SIZE_BYTES + 1024 * 1024
RATE_LIMIT_REQUESTS = 15
RATE_LIMIT_WINDOW_SECONDS = 60
GEMINI_CONCURRENCY = 5
GEMINI_TIMEOUT_SECONDS = 90
RETRY_DELAYS = (1.0, 3.0)  # seconds before each retry of a temporary error
GEMINI_MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.8-flash")

# Guard against decompression bombs in Pillow
Image.MAX_IMAGE_PIXELS = 40_000_000
