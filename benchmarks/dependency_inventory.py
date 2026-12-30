"""Report the universal lock graph, local RECORD footprint and PyPI release metadata."""

from __future__ import annotations

import argparse
import hashlib
import http.client
import json
import platform
import re
import ssl
import sys
import tomllib
from concurrent.futures import ThreadPoolExecutor
from datetime import UTC, datetime
from importlib import metadata
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
LIMIT = 4 * 1024 * 1024
AREAS = {
    "documents": "defusedxml lxml openpyxl et-xmlfile xlrd pyyaml",
    "rendering": "pdfplumber pdfminer-six charset-normalizer cryptography cffi pycparser pypdfium2 pillow pytesseract",
    "network": "anyio httpx httpcore certifi h11 idna fastapi starlette uvicorn click python-multipart",
    "validation": "pydantic pydantic-core typing-extensions typing-inspection annotated-doc annotated-types",
    "devices": "pyserial customtkinter darkdetect",
    "distribution": "altgraph pyinstaller pyinstaller-hooks-contrib macholib pefile pywin32-ctypes packaging setuptools",
    "verification": "ast-serialize bandit colorama coverage greenlet iniconfig librt markdown-it-py mdurl mypy mypy-extensions pathspec playwright pluggy pygments pytest pytest-cov rich ruff stevedore tomli",
}
AREA = {name: key for key, names in AREAS.items() for name in names.split()}


def release(name: str, version: str, context: ssl.SSLContext) -> dict[str, Any]:
    """Read public metadata only, without redirects or any project identifiers."""
    if name not in AREA or not re.fullmatch(r"[a-zA-Z0-9.]+", version):
        raise ValueError(f"Unreviewed dependency or version for {name}")
    path = f"/pypi/{name}/{version}/json"
    conn = http.client.HTTPSConnection("pypi.org", timeout=12, context=context)
    try:
        conn.request("GET", path, headers={"Accept": "application/json"})
        with conn.getresponse() as response:
            if response.status != 200 or response.headers.get_content_type() != "application/json":
                raise ValueError(f"Invalid metadata for {name} (HTTP {response.status})")
            raw = response.read(LIMIT + 1)
            if len(raw) > LIMIT:
                raise ValueError(f"Oversized metadata for {name}")
    finally:
        conn.close()
    doc: dict[str, Any] = json.loads(raw)
    info = doc["info"]
    actual = re.sub("[-_.]+", "-", info["name"].lower())
    if actual != name or info["version"] != version:
        raise ValueError(f"Wrong release returned for {name}")
    return doc


def local(name: str, version: str) -> dict[str, Any] | None:
    try:
        dist = metadata.distribution(name)
    except metadata.PackageNotFoundError:
        return None
    if dist.version != version or not dist.files:
        raise ValueError(f"Installed version or file inventory differs from lock for {name}")
    files = [f for f in dist.files if f.suffix != ".pyc" and f.size is not None]
    return {
        "record_bytes": sum(f.size or 0 for f in files),
        "native_files": sorted(
            str(f) for f in files if f.suffix.lower() in {".dll", ".so", ".pyd", ".exe", ".dylib"}
        ),
        "license_expression": dist.metadata["License-Expression"]
        if "License-Expression" in dist.metadata
        else None,
    }


def describe(pkg: dict[str, Any], context: ssl.SSLContext) -> dict[str, Any]:
    name, version = pkg["name"], pkg["version"]
    if pkg["source"] != {"registry": "https://pypi.org/simple"}:
        raise ValueError(f"Unexpected registry for {name}")
    doc = release(name, version, context)
    info = doc["info"]
    installed = local(name, version)
    licenses = [s.rsplit(" :: ", 1)[-1] for s in info["classifiers"] if s.startswith("License ::")]
    license_name = info["license_expression"] or info["license"] or " / ".join(licenses)
    if not license_name and installed:
        license_name = installed["license_expression"]
    wheels = pkg["wheels"]
    artifacts = [pkg["sdist"], *wheels]
    hashes = {f["digests"]["sha256"] for f in doc["urls"] if not f["yanked"]}
    if any(f["hash"].removeprefix("sha256:") not in hashes for f in artifacts):
        raise ValueError(f"Missing, mismatched or yanked release artifact for {name}")
    return {
        "version": version,
        "area": AREA[name],
        "dependencies": pkg.get("dependencies", []),
        "optional": pkg.get("optional-dependencies", {}),
        "license": license_name or "NOT AVAILABLE",
        "requires_python": info["requires_python"],
        "first_upload": min(f["upload-time"][:10] for f in artifacts),
        "installed": installed,
        "checked_files": len(artifacts),
        "wheel_bytes": {
            key: min(
                (f["size"] for f in wheels if re.search(pattern, f["url"].rsplit("/", 1)[-1])),
                default=None,
            )
            for key, pattern in (
                ("portable", r"-any\.whl$"),
                ("windows_x64", r"-win_amd64\.whl$"),
                ("linux_x64", r"linux.*x86_64\.whl$"),
            )
        },
        "advisories": [
            {"id": a["id"], "aliases": sorted(a["aliases"]), "fixed_in": sorted(a["fixed_in"])}
            for a in doc["vulnerabilities"]
            if not a["withdrawn"]
        ],
    }


def inventory() -> dict[str, Any]:
    raw = (ROOT / "uv.lock").read_bytes()
    packages = tomllib.loads(raw.decode("utf-8"))["package"]
    project = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    nodes = {p["name"]: p for p in packages}
    if len(nodes) != len(packages):
        raise ValueError("Multiple versions per name require a version-qualified graph")
    root = nodes.pop(project["project"]["name"])
    context = ssl.create_default_context()
    with ThreadPoolExecutor(max_workers=4) as pool:
        results = {name: pool.submit(describe, node, context) for name, node in nodes.items()}
        public = {name: future.result() for name, future in results.items()}
    return {
        "audit_date_utc": datetime.now(UTC).date().isoformat(),
        "python": platform.python_version(),
        "system": platform.system(),
        "architecture": platform.machine(),
        "lock_sha256": hashlib.sha256(raw).hexdigest(),
        "build_requires": project["build-system"]["requires"],
        "direct": root["dependencies"],
        "extras": root["optional-dependencies"],
        "packages": public,
        "advisory_count": sum(len(r["advisories"]) for r in public.values()),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--online", action="store_true", required=True, help="Query PyPI via HTTPS")
    parser.parse_args()
    result = inventory()
    sys.stdout.buffer.write((json.dumps(result, indent=2, sort_keys=True) + "\n").encode())
    return 1 if result["advisory_count"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
