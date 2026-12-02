#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "$SCRIPT_DIR/../.." && pwd)"
cd "$PROJECT_ROOT"

VENV_PYTHON="$PROJECT_ROOT/.venv/bin/python"

# Install when there is no environment, an earlier install failed, or requirements.txt changed.
needs_install() {
  [ -x "$VENV_PYTHON" ] || return 0
  "$VENV_PYTHON" - "$PROJECT_ROOT/requirements.txt" "$PROJECT_ROOT/.venv/.requirements-installed" <<'PY' || return 0
import hashlib, pathlib, sys
stamp = pathlib.Path(sys.argv[2])
want = hashlib.sha256(pathlib.Path(sys.argv[1]).read_bytes()).hexdigest()
sys.exit(0 if stamp.exists() and stamp.read_text() == want else 1)
PY
  return 1
}

if needs_install; then
  bash "$SCRIPT_DIR/install_requirements.sh"
fi

if [ ! -f "$PROJECT_ROOT/.env" ] && [ -f "$PROJECT_ROOT/.env.example" ]; then
  cp "$PROJECT_ROOT/.env.example" "$PROJECT_ROOT/.env"
  echo "Created .env from .env.example. Remember to set GEMINI_API_KEY in .env!"
fi

# Rebuild static/tailwind.css if a page file changed (skipped quietly when offline).
"$VENV_PYTHON" tools/build_css.py --if-stale || true

echo "Starting Adaptive Batch Image-to-Document Extractor at http://127.0.0.1:8000 ..."
# Open the browser once the server answers, not before.
(
  for _ in $(seq 1 60); do
    if "$VENV_PYTHON" -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8000/', timeout=1)" >/dev/null 2>&1; then
      if command -v xdg-open >/dev/null 2>&1; then
        xdg-open "http://127.0.0.1:8000" >/dev/null 2>&1
      elif command -v open >/dev/null 2>&1; then
        open "http://127.0.0.1:8000" >/dev/null 2>&1
      fi
      break
    fi
    sleep 0.5
  done
) &

exec "$VENV_PYTHON" -m uvicorn main:app --reload --host 127.0.0.1 --port 8000
