#!/usr/bin/env bash
# DefFileGenerator - POSIX Developer Bootstrap Script
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$REPO_ROOT"

if [ -d ".githooks" ]; then
    git config core.hooksPath .githooks
    echo "[+] Configured Git hooks path: .githooks"
fi

if [ -x "$REPO_ROOT/.venv/bin/python" ]; then
    PY="$REPO_ROOT/.venv/bin/python"
else
    PY="$(command -v python3 || command -v python)"
fi

"$PY" -m DefFileGenerator.main --version
"$PY" scripts/dev_actions.py repo-hygiene
echo "[SUCCESS] Environment & repository hygiene verified."
