#!/usr/bin/env python3
"""Deterministic frontend bundler for Web Studio (web/frontend/*.js -> web/static/app.js)."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))
FRONTEND_DIR = REPO_ROOT / "web" / "frontend"
OUTPUT_FILE = REPO_ROOT / "web" / "static" / "app.js"

HEADER = "document.addEventListener('DOMContentLoaded', () => {\n"
FOOTER = "});\n"


def build_bundle() -> str:
    """Concatenate ordered web/frontend/*.js modules inside the DOMContentLoaded wrapper."""
    parts = sorted(FRONTEND_DIR.glob("*.js"))
    if not parts:
        raise RuntimeError(f"No module files found under {FRONTEND_DIR}")
    body = "".join(part.read_text(encoding="utf-8") for part in parts)
    return HEADER + body + FOOTER


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Build or verify web/static/app.js from web/frontend/"
    )
    parser.add_argument(
        "--check",
        action="store_true",
        help="Verify web/static/app.js matches web/frontend/*.js without writing.",
    )
    args = parser.parse_args(argv)

    bundle = build_bundle()
    module_count = len(list(FRONTEND_DIR.glob("*.js")))
    if args.check:
        if not OUTPUT_FILE.is_file():
            print(f"MISSING: {OUTPUT_FILE}", file=sys.stderr)
            return 1
        current = OUTPUT_FILE.read_text(encoding="utf-8")
        if current != bundle:
            print(f"OUT OF SYNC: {OUTPUT_FILE} differs from {FRONTEND_DIR}/*.js", file=sys.stderr)
            return 1
        print(f"FRONTEND_BUNDLE=OK ({module_count} modules, {len(bundle)} bytes)")
        return 0

    from DefFileGenerator.io_utils import staged_bytes_output

    with staged_bytes_output(OUTPUT_FILE) as handle:
        handle.write(bundle.encode("utf-8"))
    print(f"Wrote {OUTPUT_FILE} ({len(bundle)} bytes)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
