#!/usr/bin/env sh
# DefFileGenerator - POSIX Developer Bootstrap Script
set -eu

REPO_ROOT="$(git rev-parse --show-toplevel 2>/dev/null || pwd)"
cd "$REPO_ROOT"
COMMON_DIR="$(git rev-parse --git-common-dir 2>/dev/null || printf '%s/.git' "$REPO_ROOT")"
COMMON_ROOT="$(cd "$COMMON_DIR/.." 2>/dev/null && pwd || printf '%s' "$REPO_ROOT")"

if [ -d ".githooks" ]; then
    git config core.hooksPath .githooks
    echo "[+] Configured Git hooks path: .githooks"
fi

PY=""
for candidate in \
    "$REPO_ROOT/.venv/Scripts/python.exe" \
    "$REPO_ROOT/.venv/bin/python" \
    "$COMMON_ROOT/.venv/Scripts/python.exe" \
    "$COMMON_ROOT/.venv/bin/python"; do
    if [ -f "$candidate" ] && [ -x "$candidate" ]; then
        PY="$candidate"
        break
    fi
done

if [ -z "$PY" ]; then
    PY="$(command -v python3 || command -v python || true)"
fi
if [ -z "$PY" ]; then
    echo "[ERROR] Python interpreter not found." >&2
    exit 1
fi

PYTHONDONTWRITEBYTECODE=1 "$PY" -m DefFileGenerator.main --version
PYTHONDONTWRITEBYTECODE=1 "$PY" scripts/dev_actions.py repo-hygiene
echo "[SUCCESS] Environment & repository hygiene verified."
