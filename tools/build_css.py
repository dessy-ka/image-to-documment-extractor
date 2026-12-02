"""Build static/tailwind.css from the classes used in the page.

    python tools/build_css.py              rebuild now
    python tools/build_css.py --if-stale   rebuild only if a page file is newer (used by the start scripts)
    python tools/build_css.py --check      fail if the committed CSS is out of date (used by CI)

The Tailwind standalone program is downloaded once into .tools/ and checked
against the checksum published with the release. The built CSS is committed,
so running the app never needs the program or a network connection.
"""

import argparse
import hashlib
import platform
import shutil
import stat
import subprocess
import sys
import tempfile
import urllib.request
from pathlib import Path

VERSION = "v3.4.17"
ROOT = Path(__file__).resolve().parent.parent
TOOLS = ROOT / ".tools"
OUTPUT = ROOT / "static" / "tailwind.css"
INPUTS = [
    ROOT / "tailwind.config.js",
    ROOT / "static" / "input.css",
    ROOT / "static" / "index.html",
    *sorted((ROOT / "static").glob("app-*.js")),
]
RELEASE = f"https://github.com/tailwindlabs/tailwindcss/releases/download/{VERSION}"


def asset_name() -> str:
    system = platform.system().lower()
    machine = platform.machine().lower()
    arch = "arm64" if machine in ("arm64", "aarch64") else "x64"
    if system == "windows":
        return "tailwindcss-windows-x64.exe"
    if system == "darwin":
        return f"tailwindcss-macos-{arch}"
    return f"tailwindcss-linux-{arch}"


def fetch(url: str) -> bytes:
    with urllib.request.urlopen(url, timeout=120) as response:
        return response.read()


def ensure_binary() -> Path:
    name = asset_name()
    binary = TOOLS / f"{VERSION}-{name}"
    if binary.exists():
        return binary
    print(f"Downloading Tailwind {VERSION} ({name}), once ...")
    data = fetch(f"{RELEASE}/{name}")
    sums = fetch(f"{RELEASE}/sha256sums.txt").decode()
    expected = next((ln.split()[0] for ln in sums.splitlines() if ln.split()[-1].lstrip("*./") == name), None)
    if expected is None or hashlib.sha256(data).hexdigest() != expected:
        raise SystemExit("Checksum of the downloaded Tailwind program did not match; not using it.")
    TOOLS.mkdir(exist_ok=True)
    binary.write_bytes(data)
    binary.chmod(binary.stat().st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)
    return binary


def build(binary: Path, output: Path) -> None:
    subprocess.run(
        [str(binary), "-c", str(ROOT / "tailwind.config.js"), "-i", str(ROOT / "static" / "input.css"),
         "-o", str(output), "--minify"],
        cwd=ROOT, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )


def is_stale() -> bool:
    if not OUTPUT.exists():
        return True
    built = OUTPUT.stat().st_mtime
    return any(p.stat().st_mtime > built for p in INPUTS if p.exists())


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--if-stale", action="store_true")
    mode.add_argument("--check", action="store_true")
    args = parser.parse_args()

    if args.if_stale and not is_stale():
        return 0
    try:
        binary = ensure_binary()
    except Exception as error:  # offline, blocked, bad checksum
        if args.if_stale:
            print(f"Could not update the styles ({error}); using the saved static/tailwind.css.")
            return 0
        raise
    if args.check:
        with tempfile.TemporaryDirectory() as tmp:
            fresh = Path(tmp) / "tailwind.css"
            build(binary, fresh)
            if not OUTPUT.exists() or fresh.read_bytes() != OUTPUT.read_bytes():
                print("static/tailwind.css is out of date. Run: python tools/build_css.py")
                return 1
        print("static/tailwind.css is up to date.")
        return 0
    build(binary, OUTPUT)
    print(f"Built {OUTPUT.relative_to(ROOT)} ({OUTPUT.stat().st_size // 1024} KB).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
