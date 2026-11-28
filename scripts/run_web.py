#!/usr/bin/env python3
"""
Convenience launcher for the WebdynSunPM Studio Web Application.
Usage:
    python scripts/run_web.py [--host 127.0.0.1] [--port 8000] [--open]
"""

import sys
from pathlib import Path

# Add project root to sys.path
root_dir = Path(__file__).resolve().parent.parent
if str(root_dir) not in sys.path:
    sys.path.insert(0, str(root_dir))

from web.app import run_server_cli  # noqa: E402

if __name__ == "__main__":
    run_server_cli()
