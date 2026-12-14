#!/usr/bin/env python3
"""
FastAPI Web Backend for WebdynSunPM DefFileGenerator.

Provides REST API endpoints for converting register documentation files
and validating definition files, completely decoupled from the core generator.
"""

import csv
import hashlib
import io
import json
import logging
import math
import os
import re
import sys
import tempfile
import threading
import zipfile
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager
from dataclasses import dataclass
from itertools import islice
from pathlib import Path
from typing import Any, Literal

import anyio

# Inject parent directory to import core modules cleanly
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile  # noqa: E402
from fastapi.concurrency import run_in_threadpool  # noqa: E402
from fastapi.middleware.cors import CORSMiddleware  # noqa: E402
from fastapi.responses import FileResponse, JSONResponse, Response  # noqa: E402
from fastapi.routing import APIRoute  # noqa: E402
from fastapi.staticfiles import StaticFiles  # noqa: E402
from pydantic import BaseModel, StrictFloat, StrictInt  # noqa: E402
from starlette.datastructures import Headers, MutableHeaders  # noqa: E402
from starlette.exceptions import HTTPException as StarletteHTTPException  # noqa: E402
from starlette.formparsers import MultiPartException  # noqa: E402
from starlette.types import ASGIApp, Message, Receive, Scope, Send  # noqa: E402

from DefFileGenerator._version import __version__  # noqa: E402
from DefFileGenerator.def_gen import (  # noqa: E402
    Generator,
    GeneratorConfig,
    ValidationReport,
    run_generator,
)
from DefFileGenerator.discovery.models import ExportTarget  # noqa: E402
from DefFileGenerator.extractor import Extractor, peek_generator  # noqa: E402
from DefFileGenerator.io_utils import definition_preview, iter_definition_csvs  # noqa: E402
from DefFileGenerator.project_layout import ProjectLayout  # noqa: E402

logger = logging.getLogger("DefFileGenerator.web")

MAX_UPLOAD_BYTES = 10 * 1024 * 1024
UPLOAD_CHUNK_BYTES = 1024 * 1024
MAX_WEB_REGISTERS = 65536
MAX_MULTIPART_OVERHEAD_BYTES = 64 * 1024
MAX_EDIT_BYTES = MAX_WEB_REGISTERS * 512
_INVALID_FILENAME_CHARS = frozenset('<>:"|?*\x00')
_DEVICE_NAME = re.compile(r"(?:CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|(?:COM|LPT)[0-9¹²³])", re.I)


def _sanitize_upload_filename(raw_filename: str | None, *, allow_basename: bool = False) -> str:
    """Validate and extract a safe basename free of traversal and OS-illegal characters."""
    if not raw_filename:
        raise HTTPException(status_code=400, detail="Uploaded file must have a filename.")
    normalized = raw_filename.replace("\\", "/").strip()
    safe_filename = normalized.rsplit("/", 1)[-1]
    if (
        not safe_filename
        or (not allow_basename and normalized != safe_filename)
        or safe_filename.endswith((".", " "))
        or len(safe_filename.encode("utf-8")) > 255
        or _DEVICE_NAME.fullmatch(safe_filename.partition(".")[0].rstrip())
        or any(ch in _INVALID_FILENAME_CHARS or ord(ch) < 32 for ch in safe_filename)
    ):
        raise HTTPException(status_code=400, detail="Invalid filename provided.")
    return safe_filename


def _classify_pillar_issues(issues: list[str]) -> dict[str, bool]:
    """Map Apollo 5-Pillar diagnostic messages to structured UI pillar booleans."""
    naming_ok = not any(
        token in iss.lower() for iss in issues for token in ("filename", "prefix", "underscore")
    )
    addressing_ok = not any("address" in iss.lower() for iss in issues)
    fc_ok = not any("function code" in iss.lower() for iss in issues)
    action_ok = not any("action code" in iss.lower() for iss in issues)
    tags_ok = not any("tag" in iss.lower() for iss in issues)
    encoding_ok = not any(
        token in iss.lower()
        for iss in issues
        for token in (
            "bom",
            "utf-8",
            "columns",
            "header",
            "protocol",
            "empty",
            "no register rows",
            "bare lf",
            "double cr",
            "index mismatch",
            "data type",
            "schema",
            "delimiter",
            "unable to read",
        )
    )
    if issues and all((naming_ok, addressing_ok, fc_ok, action_ok, tags_ok, encoding_ok)):
        encoding_ok = False
    return {
        "naming": naming_ok,
        "addressing": addressing_ok,
        "function_codes": fc_ok,
        "action_codes": action_ok,
        "tags": tags_ok,
        "encoding_schema": encoding_ok,
    }


UPLOAD_PATHS = frozenset(
    {
        "/api/convert",
        "/api/validate",
        "/api/tag",
        "/api/audit",
        "/api/pillars",
        "/api/discovery/upload",
        "/api/sunspec/evaluate",
    }
)


class UploadBodyLimitMiddleware:
    """Limit actual POST bytes before multipart spooling or JSON decoding."""

    def __init__(self, app: ASGIApp):
        self.app = app

    async def __call__(self, scope: Scope, receive: Receive, send: Send) -> None:
        if scope["type"] != "http" or scope["method"] != "POST":
            await self.app(scope, receive, send)
            return

        maximum = MAX_UPLOAD_BYTES
        detail = f"Request exceeds the {maximum} byte limit."
        if scope["path"] in UPLOAD_PATHS:
            maximum += MAX_MULTIPART_OVERHEAD_BYTES
            detail = f"Upload request exceeds the {MAX_UPLOAD_BYTES // (1024 * 1024)} MiB limit plus bounded multipart metadata."
        elif scope["path"] == "/api/definition/revalidate":
            maximum = MAX_EDIT_BYTES
            detail = f"Definition exceeds the {maximum} byte limit."
        rejection = JSONResponse(
            status_code=413,
            content={"detail": detail},
        )
        for name, value in scope.get("headers", []):
            if name.lower() == b"content-length":
                try:
                    too_large = int(value) > maximum
                except ValueError:
                    too_large = (
                        False  # The actual-byte limit also covers malformed or absent lengths.
                    )
                if too_large:
                    await rejection(scope, receive, send)
                    return

        total = 0
        exceeded = False

        async def bounded_receive() -> Message:
            nonlocal total, exceeded
            message = await receive()
            if message["type"] == "http.request":
                total += len(message.get("body", b""))
                if total > maximum:
                    exceeded = True
                    # This exception is recognized by all supported Starlette multipart
                    # parsers, which close partial spool files before propagating it.
                    raise MultiPartException("Upload request body exceeds its maximum size.")
            return message

        async def bounded_send(message: Message) -> None:
            if not exceeded:
                await send(message)

        try:
            await self.app(scope, bounded_receive, bounded_send)
        except MultiPartException:
            if not exceeded:
                raise
        if exceeded:
            await rejection(scope, receive, send)


class BrowserSecurityMiddleware:
    """Protect Studio pages and prevent cross-origin browser writes to version history."""

    def __init__(self, app: ASGIApp):
        self.app = app

    async def __call__(self, scope: Scope, receive: Receive, send: Send) -> None:
        if scope["type"] != "http":
            await self.app(scope, receive, send)
            return

        async def send_headers(message: Message) -> None:
            if message["type"] == "http.response.start":
                headers = MutableHeaders(scope=message)
                headers["X-Content-Type-Options"] = "nosniff"
                headers["Referrer-Policy"] = "no-referrer"
                headers["X-Frame-Options"] = "DENY"
                policy = "frame-ancestors 'none'; base-uri 'none'; object-src 'none'"
                if scope["path"] in ("/", "/static/index.html"):
                    policy += "; script-src 'self'; connect-src 'self'; img-src 'self' data:"
                headers["Content-Security-Policy"] = policy
            await send(message)

        if scope["method"] == "POST" and scope["path"].startswith("/api/versions/"):
            headers = Headers(scope=scope)
            origin = headers.get("origin")
            expected = f"{scope['scheme']}://{headers.get('host', '')}"
            if (origin and origin != expected) or headers.get("sec-fetch-site") in (
                "cross-site",
                "same-site",
            ):
                await JSONResponse(
                    status_code=403,
                    content={"detail": "Cross-origin version changes are forbidden."},
                )(scope, receive, send_headers)
                return
        await self.app(scope, receive, send_headers)


class UploadRoute(APIRoute):
    """Apply file-count limits before FastAPI parses the same cached form."""

    def get_route_handler(self):
        original_handler = super().get_route_handler()

        async def handler(request: Request):
            if request.method == "POST" and request.url.path in UPLOAD_PATHS:
                try:
                    await request.form(max_files=1, max_fields=10)
                except StarletteHTTPException as exc:
                    if "Too many files" in str(exc.detail):
                        raise HTTPException(
                            status_code=413, detail="Only one uploaded file is allowed."
                        ) from None
                    raise
            return await original_handler(request)

        return handler


app = FastAPI(
    title="WebdynSunPM Definition Generator API",
    description="REST API for parsing Modbus register documentation and generating validated WebdynSunPM definition files.",
    version=__version__,
)
app.router.route_class = UploadRoute
app.add_middleware(UploadBodyLimitMiddleware)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)
app.add_middleware(BrowserSecurityMiddleware)


class HealthResponse(BaseModel):
    status: str
    version: str
    stats: dict[str, Any] = {}


class ValidationIssueItem(BaseModel):
    line: int
    severity: str
    code: str
    field: str
    message: str


class ConvertResponse(BaseModel):
    success: bool
    is_valid: bool
    filename: str
    register_count: int
    extracted_count: int
    preview: list[dict[str, Any]]
    csv_content: str
    issues: list[ValidationIssueItem]
    stats: dict[str, Any]
    sunspec_generated: bool = False
    sunspec_files: list[dict[str, Any]] = []
    sunspec_reason: str | None = None


class InspectResponse(BaseModel):
    success: bool
    filename: str
    category: str
    manufacturer: str
    model: str
    size_kb: float
    register_count: int
    pillars_valid: bool
    pillar_issues: list[str] = []
    header: dict[str, str] = {}
    registers: list[dict[str, Any]] = []
    csv_content: str = ""


class WiringPlateItem(BaseModel):
    filename: str
    title: str
    category: str
    image_url: str


class WiringPlatesCatalogResponse(BaseModel):
    success: bool
    count: int
    plates: list[WiringPlateItem] = []


class WiringRangeResponse(BaseModel):
    success: bool
    filename: str
    manufacturer: str
    model: str
    range_image_url: str | None = None
    range_image_filename: str | None = None
    has_range_diagram: bool = False
    hd_plates: list[WiringPlateItem] = []


class CompanionIniResponse(BaseModel):
    success: bool
    filename: str
    exists: bool
    ini_filename: str | None = None
    verified: bool = False
    issues: list[str] = []
    request_count: int = 0
    variable_count: int = 0
    requests: list[dict[str, str]] = []
    variables: list[dict[str, str]] = []
    omitted_64bit_registers: list[dict[str, str]] = []
    raw_preview: str = ""


class RegisterEditItem(BaseModel):
    index: StrictInt | None = None
    reg_type: str = "3"
    address: StrictInt | str
    data_type: str = "U16"
    operation: str = ""
    name: str
    tag: str = ""
    factor: str | StrictFloat = "1.000000"
    offset: str | StrictFloat = "0.000000"
    unit: str = ""
    action: str = "4"


class RevalidateDefinitionRequest(BaseModel):
    filename: str
    protocol: str = "Modbus"
    category: str = "Inverter"
    manufacturer: str = "Vendor"
    model: str = "Model"
    registers: list[RegisterEditItem]
    auto_tag: bool = True


class RevalidateDefinitionResponse(BaseModel):
    success: bool
    is_valid: bool
    filename: str
    register_count: int
    issues: list[str] = []
    pillars: dict[str, bool] = {}
    csv_content: str
    preview: list[dict[str, Any]] = []


class SunSpecTargetItem(BaseModel):
    prefix: str
    manufacturer: str
    model_name: str
    profile: str
    topology: str
    model_ids: list[int]
    base_address: int
    common_model_length: int
    functional_scope: str
    filename: str


class SunSpecEvaluateResponse(BaseModel):
    success: bool
    should_generate: bool
    is_skipped: bool
    is_forced: bool
    reason: str
    detected_models: list[int] = []
    detected_profiles: list[str] = []
    targets: list[SunSpecTargetItem] = []


class SunSpecGenerateRequest(BaseModel):
    manufacturer: str = "Generic"
    model: str = "SunSpec"
    category: str = "Inverter"
    base_address: StrictInt = 40000
    common_model_len: StrictInt = 65
    profile: str = "DER700"
    topology: str = "ThreePhase"
    model_ids: list[StrictInt] = []
    mppt_ports: StrictInt = 0


class SunSpecGenerateResponse(BaseModel):
    success: bool
    filename: str
    register_count: int
    is_valid: bool
    issues: list[str] = []
    csv_content: str
    preview: list[dict[str, Any]] = []


class ValidateResponse(BaseModel):
    filename: str
    valid: bool
    register_count: int
    issues: list[ValidationIssueItem]
    stats: dict[str, Any]


class TagResponse(BaseModel):
    success: bool
    filename: str
    tags_updated: int
    updated_count: int
    register_count: int
    total_registers: int
    preview: list[dict[str, Any]]
    csv_content: str
    stats: dict[str, Any]


class AuditResponse(BaseModel):
    success: bool
    filename: str
    valid: bool
    is_valid: bool
    register_count: int
    stats: dict[str, Any]
    error_count: int
    warning_count: int
    info_count: int
    errors: list[dict[str, Any]]
    warnings: list[dict[str, Any]]
    infos: list[dict[str, Any]]
    issues: list[dict[str, Any]]
    fix_applied: dict[str, Any] | None = None
    csv_content: str | None = None
    fixed_csv_content: str | None = None
    pillars_valid: bool = True
    pillar_issues: list[str] = []


class PillarsResponse(BaseModel):
    success: bool
    filename: str
    is_valid: bool
    issues: list[str]
    pillars: dict[str, bool]
    register_count: int
    stats: dict[str, Any]


class LibraryItem(BaseModel):
    filename: str
    relative_path: str
    prefix: str
    category: str
    manufacturer: str
    model: str
    size_kb: float
    registers: int = 0
    pillars_valid: bool = True
    source: str = "production"


class DiscoveryLookupRequest(BaseModel):
    query: str
    target: str = "webdyn_sunpm"
    target_format: str | None = None
    enable_ocr: bool = True
    ocr_fallback: bool | None = None

    def get_target(self) -> str:
        return self.target_format or self.target

    def get_enable_ocr(self) -> bool:
        if self.ocr_fallback is not None:
            return self.ocr_fallback
        return self.enable_ocr


class DiscoveryResponse(BaseModel):
    success: bool
    status: str
    query: str
    manufacturer: str | None = None
    model: str | None = None
    document_title: str | None = None
    document_url: str | None = None
    document_sha256: str | None = None
    register_count: int = 0
    csv_content: str | None = None
    evidence_report: str | None = None
    error_message: str | None = None
    preview: list[dict[str, Any]] = []
    identity: dict[str, Any] | None = None
    document: dict[str, Any] | None = None
    fetch: dict[str, Any] | None = None
    validation: dict[str, Any] | None = None


class CommitRequest(BaseModel):
    message: str
    author: str | None = None
    path: str = "production"
    tag: str | None = None


class RestoreRequest(BaseModel):
    commit_id: str
    target_dir: str = "production"
    file_name: str | None = None


@asynccontextmanager
async def _upload_workspace() -> AsyncIterator[str]:
    workspace = await run_in_threadpool(tempfile.TemporaryDirectory)
    try:
        yield workspace.name
    finally:
        with anyio.CancelScope(shield=True):
            await run_in_threadpool(workspace.cleanup)


async def _save_upload(file: UploadFile, destination: str) -> None:
    """Persist an upload in bounded chunks and reject oversized payloads."""
    total = 0
    try:
        async with await anyio.open_file(destination, "wb") as output:
            while True:
                chunk = await file.read(UPLOAD_CHUNK_BYTES)
                if not chunk:
                    break
                total += len(chunk)
                if total > MAX_UPLOAD_BYTES:
                    raise HTTPException(
                        status_code=413,
                        detail=f"Uploaded file exceeds the {MAX_UPLOAD_BYTES // (1024 * 1024)} MiB limit.",
                    )
                await output.write(chunk)
    finally:
        with anyio.CancelScope(shield=True):
            await file.close()


@dataclass(frozen=True)
class _CachedCatalogFile:
    mtime_ns: int
    size: int
    item: LibraryItem


@dataclass
class _DirectoryCatalogSnapshot:
    files: dict[str, _CachedCatalogFile]
    items: list[LibraryItem]


@dataclass(frozen=True)
class _DirectoryCountSnapshot:
    dir_mtimes: tuple[tuple[str, int], ...]
    count: int


_LIBRARY_CATEGORY_MAP = {
    "INV": "Inverter",
    "MET": "Meter",
    "SEN": "Sensor",
    "BAT": "Battery",
    "COM": "Communication",
    "OTH": "Other",
}

_LIBRARY_CACHE_LOCK = threading.Lock()
_LIBRARY_KEY_LOCKS: dict[tuple[str, ...], threading.Lock] = {}
_LIBRARY_CATALOG_CACHE: dict[tuple[str, str], _DirectoryCatalogSnapshot] = {}
_DIR_COUNT_CACHE: dict[str, _DirectoryCountSnapshot] = {}


def _get_cache_key_lock(lock_key: tuple[str, ...]) -> threading.Lock:
    """Return a dedicated lock for a cache key to serialize concurrent cold-cache builds."""
    with _LIBRARY_CACHE_LOCK:
        lock = _LIBRARY_KEY_LOCKS.get(lock_key)
        if lock is None:
            lock = threading.Lock()
            _LIBRARY_KEY_LOCKS[lock_key] = lock
        return lock


def clear_library_cache() -> None:
    """Clear cached library catalog entries and health directory counts."""
    with _LIBRARY_CACHE_LOCK:
        _LIBRARY_CATALOG_CACHE.clear()
        _DIR_COUNT_CACHE.clear()


def get_library_cache_stats() -> dict[str, Any]:
    """Return a thread-safe snapshot of current library cache sizes."""
    with _LIBRARY_CACHE_LOCK:
        return {
            "catalog_roots": len(_LIBRARY_CATALOG_CACHE),
            "catalog_entries": {
                f"{source}:{root}": len(snapshot.items)
                for (root, source), snapshot in _LIBRARY_CATALOG_CACHE.items()
            },
            "count_roots": len(_DIR_COUNT_CACHE),
        }


def _collect_dir_mtimes(root: Path) -> tuple[tuple[str, int], ...]:
    """Collect (dir_path, st_mtime_ns) for root and all non-sources subdirectories."""
    if not root.is_dir():
        return ()
    mtimes: list[tuple[str, int]] = []
    stack: list[Path] = [root]
    while stack:
        current = stack.pop()
        try:
            st = os.stat(current)
            mtimes.append((str(current), st.st_mtime_ns))
            with os.scandir(current) as it:
                for entry in it:
                    if entry.name.casefold() == "sources":
                        continue
                    if entry.is_dir(follow_symlinks=False):
                        stack.append(Path(entry.path))
        except OSError:
            continue
    mtimes.sort(key=lambda pair: pair[0])
    return tuple(mtimes)


def _get_directory_csv_count(dir_path: str) -> int:
    """Return the count of non-sources CSV files under dir_path, validated by directory mtimes."""
    resolved_key = os.path.normcase(os.path.realpath(dir_path))
    key_lock = _get_cache_key_lock(("count", resolved_key))
    with key_lock:
        with _LIBRARY_CACHE_LOCK:
            cached = _DIR_COUNT_CACHE.get(resolved_key)
        if cached is not None and cached.dir_mtimes:
            is_valid = True
            try:
                for d_path, expected_mtime in cached.dir_mtimes:
                    if os.stat(d_path).st_mtime_ns != expected_mtime:
                        is_valid = False
                        break
            except OSError:
                is_valid = False
            if is_valid:
                return cached.count

        root_path = Path(dir_path)
        count = len(iter_definition_csvs(root_path))
        dir_mtimes = _collect_dir_mtimes(root_path)
        snapshot = _DirectoryCountSnapshot(dir_mtimes=dir_mtimes, count=count)
        with _LIBRARY_CACHE_LOCK:
            _DIR_COUNT_CACHE[resolved_key] = snapshot
        return count


def _count_csv_registers(filepath: str) -> int:
    """Count non-empty data rows (excluding header) in a definition CSV file."""
    try:
        with open(filepath, encoding="utf-8", errors="ignore") as fp:
            return max(0, sum(1 for line in fp if line.strip()) - 1)
    except Exception:
        return 0


def _scan_definition_entries(root: Path) -> list[tuple[str, str, int, int]]:
    """Walk root via os.scandir skipping sources/ and return sorted (path, name, mtime_ns, size)."""
    if not root.is_dir():
        return []
    entries: list[tuple[str, str, int, int]] = []
    stack: list[Path] = [root]
    while stack:
        current = stack.pop()
        try:
            with os.scandir(current) as it:
                for entry in it:
                    if entry.name.casefold() == "sources":
                        continue
                    try:
                        if entry.is_dir(follow_symlinks=False):
                            stack.append(Path(entry.path))
                        elif entry.is_file(follow_symlinks=False) and entry.name.lower().endswith(
                            ".csv"
                        ):
                            st = entry.stat(follow_symlinks=False)
                            entries.append((entry.path, entry.name, st.st_mtime_ns, st.st_size))
                    except OSError:
                        continue
        except OSError:
            continue
    entries.sort(key=lambda row: Path(row[0]))
    return entries


def _get_directory_catalog(target_dir: str, source_name: str) -> list[LibraryItem]:
    """Return cached LibraryItem entries for target_dir, recomputing only changed files."""
    from DefFileGenerator.production_governor import verify_file_pillars

    resolved_key = os.path.normcase(os.path.realpath(target_dir))
    cache_key = (resolved_key, source_name)
    key_lock = _get_cache_key_lock(("catalog", resolved_key, source_name))
    with key_lock:
        scanned = _scan_definition_entries(Path(target_dir))
        with _LIBRARY_CACHE_LOCK:
            prev_snapshot = _LIBRARY_CATALOG_CACHE.get(cache_key)
            prev_files = prev_snapshot.files if prev_snapshot is not None else {}

        new_files: dict[str, _CachedCatalogFile] = {}
        items: list[LibraryItem] = []
        for filepath, entry_name, mtime_ns, size_bytes in scanned:
            cached_entry = prev_files.get(filepath)
            if (
                cached_entry is not None
                and cached_entry.mtime_ns == mtime_ns
                and cached_entry.size == size_bytes
            ):
                new_files[filepath] = cached_entry
                items.append(cached_entry.item)
                continue

            prefix = entry_name[:3].upper()
            cat = _LIBRARY_CATEGORY_MAP.get(prefix, "Other")
            parts = entry_name[:-4].split("_")
            mfg = parts[1] if len(parts) > 1 else "Unknown"
            model = "_".join(parts[2:]) if len(parts) > 2 else parts[-1]
            reg_count = _count_csv_registers(filepath)
            pillars_valid, _ = verify_file_pillars(Path(filepath), strict_crlf=True)
            item = LibraryItem(
                filename=entry_name,
                relative_path=Path(filepath).relative_to(target_dir).as_posix(),
                prefix=prefix,
                category=cat,
                manufacturer=mfg,
                model=model,
                size_kb=round(size_bytes / 1024, 1),
                registers=reg_count,
                pillars_valid=pillars_valid,
                source=source_name,
            )
            new_files[filepath] = _CachedCatalogFile(
                mtime_ns=mtime_ns,
                size=size_bytes,
                item=item,
            )
            items.append(item)

        with _LIBRARY_CACHE_LOCK:
            _LIBRARY_CATALOG_CACHE[cache_key] = _DirectoryCatalogSnapshot(
                files=new_files,
                items=items,
            )
        return items


def _library_layout() -> ProjectLayout:
    """Locate the catalogs in the checkout serving this Web Studio instance."""
    return ProjectLayout(Path(__file__).resolve().parents[1])


@app.get("/api/health", response_model=HealthResponse)
def health_check() -> HealthResponse:
    layout = _library_layout()
    prod_dir = str(layout.production)
    defs_dir = str(layout.definitions)
    prod_count = _get_directory_csv_count(prod_dir) if os.path.exists(prod_dir) else 0
    defs_count = _get_directory_csv_count(defs_dir) if os.path.exists(defs_dir) else 0
    return HealthResponse(
        status="ok",
        version=__version__,
        stats={
            "production_models": prod_count,
            "definitions_models": defs_count,
            "total_certified_models": prod_count,
        },
    )


@app.post("/api/convert", response_model=ConvertResponse)
async def convert_file(
    file: UploadFile = File(...),
    manufacturer: str = Form("Manufacturer"),
    model: str = Form("Model"),
    protocol: str = Form("Modbus"),
    category: str = Form("Inverter"),
    address_offset: int = Form(0, ge=-65535, le=65535),
    forced_write: str = Form(""),
    tag: bool = Form(True),
    sunspec_mode: str = Form("auto"),
    sunspec_base: int = Form(40000, ge=0, le=65535),
    sunspec_ports: int = Form(0, ge=0, le=64),
) -> ConvertResponse:
    """Convert PDF, Excel, delimited text, XML or JSON to a WebdynSunPM definition CSV."""
    if sunspec_mode not in {"auto", "force", "off"}:
        raise HTTPException(400, "Invalid SunSpec mode")
    # Legacy clients send full names here. The on-disk input always has a fixed stem.
    safe_filename = _sanitize_upload_filename(file.filename, allow_basename=True)

    ext = os.path.splitext(safe_filename)[1].lower()
    allowed_exts = {
        ".pdf",
        ".xlsx",
        ".xlsm",
        ".xltx",
        ".xltm",
        ".csv",
        ".tsv",
        ".txt",
        ".xml",
        ".json",
    }
    if ext not in allowed_exts:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file format '{ext}'. Allowed formats include PDF, Excel, CSV, TSV, TXT, XML and JSON.",
        )

    async with _upload_workspace() as temp_dir:
        input_path = os.path.join(temp_dir, f"source_input{ext}")
        output_path = os.path.join(temp_dir, "generated_definition.csv")

        await _save_upload(file, input_path)
        result = await run_in_threadpool(
            _convert_document,
            input_path,
            output_path,
            ext,
            safe_filename,
            manufacturer,
            model,
            protocol,
            category,
            address_offset,
            forced_write,
            tag,
            sunspec_mode,
            sunspec_base,
            sunspec_ports,
        )
        return ConvertResponse(**result)


def _convert_document(
    input_path: str,
    output_path: str,
    ext: str,
    safe_filename: str,
    manufacturer: str,
    model: str,
    protocol: str,
    category: str,
    address_offset: int,
    forced_write: str,
    tag: bool = True,
    sunspec_mode: str = "auto",
    sunspec_base: int = 40000,
    sunspec_ports: int = 0,
) -> dict[str, Any]:
    """Process the complete document outside the request event loop."""
    protocol = Generator.normalize_protocol(protocol)
    extractor = Extractor()
    try:
        if ext in [".xlsx", ".xlsm", ".xltx", ".xltm"]:
            raw_data = extractor.extract_from_excel(input_path)
        elif ext == ".pdf":
            raw_data = extractor.extract_from_pdf(input_path)
        elif ext in {".csv", ".tsv", ".txt"}:
            raw_data = extractor.extract_from_csv(input_path)
        elif ext == ".xml":
            raw_data = extractor.extract_from_xml(input_path)
        elif ext == ".json":
            raw_data = extractor.extract_from_json(input_path)
        else:
            raise HTTPException(status_code=400, detail=f"Unsupported file format '{ext}'.")
    except HTTPException:
        raise
    except Exception:
        logger.exception("Extraction error for %s", safe_filename)
        raise HTTPException(
            status_code=400,
            detail="Failed to extract registers from uploaded file.",
        ) from None

    try:
        has_data, raw_data_peeked = peek_generator(raw_data)
        if not has_data:
            raise HTTPException(
                status_code=400,
                detail="No readable register tables found in uploaded file.",
            )

        mapped_gen = extractor.map_and_clean(raw_data_peeked, address_offset)
        has_regs, mapped_peeked = peek_generator(mapped_gen)
        if not has_regs:
            raise HTTPException(
                status_code=400,
                detail="No valid registers mapped after field cleaning step.",
            )

        full_mapped = list(islice(mapped_peeked, MAX_WEB_REGISTERS + 1))
        if len(full_mapped) > MAX_WEB_REGISTERS:
            raise HTTPException(
                status_code=400,
                detail=f"Uploaded file contains more than {MAX_WEB_REGISTERS} registers, exceeding the maximum allowable limit of {MAX_WEB_REGISTERS}.",
            )

        # Studio previews supported rows and reports the exclusions alongside the result.
        excluded = []
        supported = []
        for line, row in enumerate(full_mapped, 2):
            dtype = Generator.normalize_type(row.get("Type") or "")
            if Generator.validate_type(dtype):
                supported.append(row)
            else:
                excluded.append(
                    dict(
                        line=line,
                        severity="WARNING",
                        code="INVALID_TYPE",
                        field="Type",
                        message=f"Skipped unsupported type {dtype}",
                    )
                )
        config = GeneratorConfig(
            input_file=input_path,
            output=output_path,
            manufacturer=manufacturer,
            model=model,
            protocol=protocol,
            category=category,
            forced_write=forced_write,
            address_offset=0,
            strict_validation=True,
        )
        if not supported or run_generator(config, input_data=supported) is False:
            raise HTTPException(
                status_code=400,
                detail="Core generator processing failed for uploaded file.",
            )
    except HTTPException:
        raise
    except Exception:
        logger.exception("Core engine processing failed for %s", safe_filename)
        raise HTTPException(
            status_code=400,
            detail="Core generator processing failed for uploaded file.",
        ) from None

    if not os.path.exists(output_path):
        raise HTTPException(status_code=500, detail="Failed to generate output CSV definition.")

    if tag:
        try:
            from DefFileGenerator.knowledge_miner import enrich_definition_file

            enrich_definition_file(output_path, output_path, equipment_type=category)
        except Exception as e:
            logger.warning("Auto-tagging warning for %s: %s", safe_filename, e)

    try:
        report = Generator().validate_csv_detailed(output_path, strict=True)
        if not report.is_valid:
            error_items = [
                f"Line {iss.line} [{iss.field or 'syntax'}]: {iss.message}"
                for iss in report.issues
                if iss.severity == "ERROR"
            ]
            sample = " | ".join(error_items[:5])
            if len(error_items) > 5:
                sample += f" (+{len(error_items) - 5} more)"
            raise HTTPException(
                status_code=400,
                detail=f"Generated definition failed strict validation: {sample}",
            )
        with open(output_path, encoding="utf-8-sig", newline="") as generated:
            csv_content = generated.read()
    except HTTPException:
        raise
    except Exception:
        logger.exception("Validation check encountered an error on generated CSV")
        raise HTTPException(
            status_code=400, detail="Failed to validate generated definition CSV."
        ) from None

    preview_rows = definition_preview(csv_content, limit=500)

    mfg_clean = "".join(
        c for c in manufacturer.lower().replace(" ", "_") if c.isalnum() or c == "_"
    )[:50]
    filename_mfg = mfg_clean or "manufacturer"
    model_clean = "".join(c for c in model.lower().replace(" ", "_") if c.isalnum() or c == "_")[
        :50
    ]
    filename_model = model_clean or "model"
    out_filename = f"{filename_mfg}_{filename_model}_definition.csv"

    sunspec_files: list[dict[str, Any]] = []
    sunspec_reason = None
    if sunspec_mode != "off":
        try:
            from DefFileGenerator.sunspec import (
                SunSpecCliMode,
                SunSpecDefinitionGenerator,
                SunSpecRelevanceEvaluator,
            )

            evaluator = SunSpecRelevanceEvaluator()
            mode_enum = (
                SunSpecCliMode(sunspec_mode.lower())
                if sunspec_mode in ("auto", "force", "off")
                else SunSpecCliMode.AUTO
            )
            decision = evaluator.evaluate(
                source_path=input_path,
                raw_text=None,
                intermediate_rows=full_mapped,
                cli_mode=mode_enum,
                manufacturer=manufacturer,
                model=model,
                category=category,
                forced_base_address=sunspec_base,
                forced_ports=sunspec_ports if sunspec_ports > 0 else None,
            )
            sunspec_reason = decision.reason
            if decision.should_generate:
                generator = SunSpecDefinitionGenerator()
                out_dir = os.path.dirname(output_path)
                for tgt in decision.targets:
                    gen_res = generator.generate(
                        target=tgt,
                        output_dir=out_dir,
                        pics_doc=decision.pics_doc,
                        force_overwrite=True,
                    )
                    if gen_res.is_valid and gen_res.output_path.exists():
                        with open(gen_res.output_path, encoding="utf-8-sig", newline="") as sf:
                            s_content = sf.read()
                        s_preview = definition_preview(s_content, limit=200)
                        sunspec_files.append(
                            {
                                "filename": gen_res.output_path.name,
                                "register_count": gen_res.register_count,
                                "is_valid": gen_res.is_valid,
                                "preview": s_preview,
                                "csv_content": s_content,
                                "profile": tgt.profile.value,
                                "topology": tgt.topology.value,
                            }
                        )
        except Exception as e:
            logger.warning("SunSpec conditional generation evaluation error: %s", e)
            sunspec_reason = f"SunSpec evaluation exception: {e}"

    return {
        "success": True,
        "is_valid": report.is_valid,
        "filename": out_filename,
        "register_count": report.register_count,
        "extracted_count": len(full_mapped),
        "preview": preview_rows,
        "csv_content": csv_content,
        "issues": excluded + _serialize_issues(report),
        "stats": report.stats,
        "sunspec_generated": len(sunspec_files) > 0,
        "sunspec_files": sunspec_files,
        "sunspec_reason": sunspec_reason,
    }


def _serialize_issues(report: ValidationReport) -> list[dict[str, Any]]:
    return [
        {
            "line": issue.line,
            "severity": issue.severity,
            "code": issue.code,
            "field": issue.field,
            "message": issue.message,
        }
        for issue in report.issues[:1000]
    ]


def _validate_document(input_path: str, safe_filename: str) -> dict[str, Any]:
    try:
        report = Generator().validate_csv_detailed(input_path, strict=True)
    except Exception:
        logger.exception("Validation error for %s", safe_filename)
        raise HTTPException(
            status_code=400, detail="Failed to validate uploaded definition CSV."
        ) from None
    return {
        "filename": safe_filename,
        "valid": report.is_valid,
        "register_count": report.register_count,
        "issues": _serialize_issues(report),
        "stats": report.stats,
    }


@app.post("/api/validate", response_model=ValidateResponse)
async def validate_file(file: UploadFile = File(...)) -> ValidateResponse:
    """Validates an uploaded WebdynSunPM CSV definition file."""
    safe_filename = _sanitize_upload_filename(file.filename, allow_basename=True)

    ext = os.path.splitext(safe_filename)[1].lower()
    if ext not in {".csv", ".txt"}:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file format '{ext}'. Validation requires a CSV definition file (.csv, .txt).",
        )

    async with _upload_workspace() as temp_dir:
        input_path = os.path.join(temp_dir, f"source_input{ext}")
        await _save_upload(file, input_path)

        result = await run_in_threadpool(_validate_document, input_path, safe_filename)
        return ValidateResponse(**result)


def _tag_document(
    input_path: str,
    output_path: str,
    safe_filename: str,
    category: str,
    overwrite: bool,
    normalize_legacy: bool,
) -> dict[str, Any]:
    from DefFileGenerator.knowledge_miner import enrich_definition_file

    try:
        count = enrich_definition_file(
            input_path=input_path,
            output_path=output_path,
            equipment_type=category,
            overwrite_existing=overwrite,
            normalize_legacy=normalize_legacy,
        )
        report = Generator().validate_csv_detailed(output_path, strict=False)
        with open(output_path, encoding="utf-8-sig", newline="") as f:
            csv_content = f.read()
    except Exception:
        logger.exception("Tagging error for %s", safe_filename)
        raise HTTPException(
            status_code=400, detail="Failed to enrich definition file with SunPM tags."
        ) from None

    preview_rows = definition_preview(csv_content, limit=500)
    return {
        "success": True,
        "filename": safe_filename,
        "tags_updated": count,
        "updated_count": count,
        "register_count": report.register_count,
        "total_registers": report.register_count,
        "preview": preview_rows,
        "csv_content": csv_content,
        "stats": report.stats,
    }


def _audit_document(
    input_path: str,
    output_path: str,
    safe_filename: str,
    strict_overlap: bool,
    auto_fix: bool,
) -> dict[str, Any]:
    from dataclasses import asdict

    from DefFileGenerator.knowledge_miner import (
        audit_definition_file,
        auto_fix_definition_file,
    )

    fix_stats = None
    target_path = input_path
    try:
        if auto_fix:
            fix_stats = auto_fix_definition_file(input_path, output_path=output_path)
            target_path = output_path
        report = audit_definition_file(target_path, strict_overlap=strict_overlap)
    except Exception:
        logger.exception("Audit error for %s", safe_filename)
        raise HTTPException(status_code=400, detail="Failed to audit definition file.") from None

    errors_list = [asdict(e) for e in report.errors]
    warnings_list = [asdict(w) for w in report.warnings]
    infos_list = [asdict(i) for i in report.infos]

    issues_list: list[dict[str, Any]] = []
    for item in errors_list:
        entry = dict(item)
        entry["level"] = "error"
        issues_list.append(entry)
    for item in warnings_list:
        entry = dict(item)
        entry["level"] = "warning"
        issues_list.append(entry)
    for item in infos_list:
        entry = dict(item)
        entry["level"] = "info"
        issues_list.append(entry)

    result: dict[str, Any] = {
        "success": True,
        "filename": safe_filename,
        "valid": report.is_valid,
        "is_valid": report.is_valid,
        "register_count": report.register_count,
        "stats": report.stats,
        "error_count": len(errors_list),
        "warning_count": len(warnings_list),
        "info_count": len(infos_list),
        "errors": errors_list,
        "warnings": warnings_list,
        "infos": infos_list,
        "issues": issues_list,
    }

    try:
        from pathlib import Path

        from DefFileGenerator.production_governor import verify_file_pillars

        pillars_valid, pillar_issues = verify_file_pillars(Path(target_path))
        result["pillars_valid"] = pillars_valid
        result["pillar_issues"] = pillar_issues
    except Exception as e:
        logger.warning("Pillars check error: %s", e)
        result["pillars_valid"] = False
        result["pillar_issues"] = [str(e)]

    if fix_stats:
        result["fix_applied"] = fix_stats
        with open(target_path, encoding="utf-8-sig", newline="") as f:
            content_fixed = f.read()
            result["csv_content"] = content_fixed
            result["fixed_csv_content"] = content_fixed
    return result


@app.post("/api/tag", response_model=TagResponse)
async def tag_file(
    file: UploadFile = File(...),
    category: str = Form(""),
    overwrite: bool = Form(False),
    normalize_legacy: bool = Form(True),
) -> TagResponse:
    """Enriches an uploaded definition CSV with canonical SunPM tags."""
    safe_filename = _sanitize_upload_filename(file.filename)
    ext = os.path.splitext(safe_filename)[1].lower()
    if ext not in {".csv", ".txt"}:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file format '{ext}'. Tagging requires a CSV definition file (.csv, .txt).",
        )

    async with _upload_workspace() as temp_dir:
        in_dir = os.path.join(temp_dir, "in")
        out_dir = os.path.join(temp_dir, "out")
        await anyio.Path(in_dir).mkdir()
        await anyio.Path(out_dir).mkdir()
        input_path = os.path.join(in_dir, safe_filename)
        output_path = os.path.join(out_dir, safe_filename)
        await _save_upload(file, input_path)

        result = await run_in_threadpool(
            _tag_document,
            input_path,
            output_path,
            safe_filename,
            category,
            overwrite,
            normalize_legacy,
        )
        return TagResponse(**result)


@app.post("/api/audit", response_model=AuditResponse)
async def audit_file(
    file: UploadFile = File(...),
    strict_overlap: bool = Form(False),
    auto_fix: bool = Form(False),
) -> AuditResponse:
    """Audits an uploaded definition CSV for syntax, address overlaps, and SunPM tag compliance."""
    safe_filename = _sanitize_upload_filename(file.filename)
    ext = os.path.splitext(safe_filename)[1].lower()
    if ext not in {".csv", ".txt"}:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file format '{ext}'. Auditing requires a CSV definition file (.csv, .txt).",
        )

    async with _upload_workspace() as temp_dir:
        in_dir = os.path.join(temp_dir, "in")
        out_dir = os.path.join(temp_dir, "out")
        await anyio.Path(in_dir).mkdir()
        await anyio.Path(out_dir).mkdir()
        input_path = os.path.join(in_dir, safe_filename)
        output_path = os.path.join(out_dir, safe_filename)
        await _save_upload(file, input_path)

        result = await run_in_threadpool(
            _audit_document,
            input_path,
            output_path,
            safe_filename,
            strict_overlap,
            auto_fix,
        )
        return AuditResponse(**result)


@app.get("/api/library", response_model=list[LibraryItem])
def get_library(
    source: str = "production",
    category: str | None = None,
    manufacturer: str | None = None,
    q: str | None = None,
) -> list[LibraryItem]:
    """Lists definitions from the selected local catalog."""
    layout = _library_layout()
    definitions_dir = str(layout.definitions)
    production_dir = str(layout.production)

    if source == "production":
        if os.path.exists(production_dir):
            target_dir = production_dir
            source_name = "production"
        elif os.path.exists(definitions_dir):
            target_dir = definitions_dir
            source_name = "definitions"
        else:
            return []
    elif os.path.exists(definitions_dir):
        target_dir = definitions_dir
        source_name = "definitions"
    elif os.path.exists(production_dir):
        target_dir = production_dir
        source_name = "production"
    else:
        return []
    all_items = _get_directory_catalog(target_dir, source_name)

    query_str = q.lower().strip() if q else None
    cat_filter = category.upper().strip() if category else None
    mfg_filter = manufacturer.lower().strip() if manufacturer else None

    if not query_str and not cat_filter and not mfg_filter:
        return list(all_items)

    catalog: list[LibraryItem] = []
    for item in all_items:
        if cat_filter and cat_filter not in (item.prefix, item.category.upper()):
            continue
        if mfg_filter and mfg_filter not in item.manufacturer.lower():
            continue
        if query_str and (
            query_str not in item.filename.lower()
            and query_str not in item.manufacturer.lower()
            and query_str not in item.model.lower()
        ):
            continue
        catalog.append(item)
    return catalog


LibrarySource = Literal["production", "definitions"]


def _is_library_definition(path: Path, root: Path) -> bool:
    if any(part.casefold() == "sources" for part in path.relative_to(root).parts):
        return False
    try:
        resolved = path.resolve()
        return (
            resolved.is_relative_to(root)
            and all(part.casefold() != "sources" for part in resolved.relative_to(root).parts)
            and resolved.is_file()
        )
    except (OSError, RuntimeError):
        return False


def _resolve_library_definition(
    filename: str, source: LibrarySource | None, relative_path: str | None
) -> Path:
    safe_filename = filename.strip()
    if (
        not safe_filename
        or not safe_filename.lower().endswith(".csv")
        or any(c in safe_filename for c in "/\\:*?[]\x00")
    ):
        raise HTTPException(status_code=400, detail="Invalid definition filename.")

    layout = _library_layout()
    roots = {"production": layout.production, "definitions": layout.definitions}
    if relative_path is not None:
        parts = relative_path.split("/")
        if (
            source is None
            or parts[-1] != safe_filename
            or any(part in ("", ".", "..") for part in parts)
            or any(c in relative_path for c in "\\:\x00")
        ):
            raise HTTPException(status_code=400, detail="Invalid library selection.")
        root = roots[source].resolve()
        candidate = root.joinpath(*parts)
        if _is_library_definition(candidate, root):
            return candidate
    else:
        selected_roots = [roots[source]] if source else roots.values()
        for directory in selected_roots:
            root = directory.resolve()
            if not root.is_dir():
                continue
            matches: list[Path] = []
            ci_matches: list[Path] = []
            target_cf = safe_filename.casefold()
            for dirpath, dirnames, filenames in os.walk(root):
                dirnames[:] = sorted(d for d in dirnames if d.casefold() != "sources")
                if safe_filename in filenames:
                    candidate = Path(dirpath) / safe_filename
                    if _is_library_definition(candidate, root):
                        matches.append(candidate)
                else:
                    for fname in filenames:
                        if fname.casefold() == target_cf:
                            candidate = Path(dirpath) / fname
                            if _is_library_definition(candidate, root):
                                ci_matches.append(candidate)
            chosen = matches if matches else ci_matches
            if len(chosen) > 1:
                raise HTTPException(status_code=409, detail="Select a specific catalog entry.")
            if chosen:
                return chosen[0]

    raise HTTPException(status_code=404, detail=f"Definition '{safe_filename}' not found.")


def _ensure_library_path_contained(file_path: Path) -> Path:
    """Resolve *file_path* and verify it remains strictly within allowed library roots."""
    resolved = file_path.resolve()
    layout = _library_layout()
    allowed_roots = (layout.production.resolve(), layout.definitions.resolve())
    if not any(resolved.is_relative_to(root) for root in allowed_roots):
        raise HTTPException(status_code=400, detail="Invalid definition path.")
    return resolved


@app.get("/api/library/{filename}/inspect", response_model=InspectResponse)
def inspect_library_file(
    filename: str, source: LibrarySource | None = None, relative_path: str | None = None
) -> InspectResponse:
    """Returns parsed registers, 5 Pillars status, and metadata for in-browser inspection."""
    file_path = _resolve_library_definition(filename, source, relative_path)
    resolved_file_path = _ensure_library_path_contained(file_path)

    from DefFileGenerator.production_governor import verify_file_pillars

    pillars_valid, pillar_issues = verify_file_pillars(resolved_file_path, strict_crlf=True)

    with open(resolved_file_path, encoding="utf-8-sig", errors="replace", newline="") as f:
        csv_content = f.read()

    rows = (row for row in csv.reader(io.StringIO(csv_content), delimiter=";") if row)
    header_cols = next(rows, None)
    if not header_cols:
        raise HTTPException(status_code=400, detail="Empty definition file.")

    protocol = header_cols[0] if len(header_cols) > 0 else "Modbus"
    category = header_cols[1] if len(header_cols) > 1 else "Inverter"
    mfg = header_cols[2] if len(header_cols) > 2 else "Unknown"
    model = header_cols[3] if len(header_cols) > 3 else "Unknown"

    registers: list[dict[str, Any]] = []
    for cols in rows:
        if len(cols) < 11:
            cols.extend([""] * (11 - len(cols)))
        registers.append(
            {
                "index": int(cols[0]) if cols[0].isdigit() else len(registers) + 1,
                "reg_type": cols[1],
                "address": cols[2],
                "data_type": cols[3],
                "operation": cols[4],
                "name": cols[5],
                "tag": cols[6],
                "factor": cols[7],
                "offset": cols[8],
                "unit": cols[9],
                "action": cols[10],
            }
        )

    size_kb = round(os.path.getsize(file_path) / 1024, 1)

    return InspectResponse(
        success=True,
        filename=file_path.name,
        category=category,
        manufacturer=mfg,
        model=model,
        size_kb=size_kb,
        register_count=len(registers),
        pillars_valid=pillars_valid,
        pillar_issues=pillar_issues,
        header={
            "protocol": protocol,
            "category": category,
            "manufacturer": mfg,
            "model": model,
        },
        registers=registers,
        csv_content=csv_content,
    )


_WIRING_IMAGE_NAME_RE = re.compile(r"^[A-Za-z0-9._-]+\.png$")

_HD_WIRING_PLATES_META: tuple[tuple[str, str, str, tuple[str, ...]], ...] = (
    (
        "webdynsunpm_pv_plant_architecture.png",
        "Sheet 1 — WebdynSunPM PV & BESS Plant Architecture",
        "Architecture",
        ("webdyn", "gateway", "plant", "architecture"),
    ),
    (
        "wiring_webdynsunpm_rs485_pinout.png",
        "Sheet 2 — WebdynSunPM RS-485 2-Wire Pinout & Jumpers",
        "RS-485",
        ("webdyn", "rs485", "serial", "pinout"),
    ),
    (
        "webdynsunpm_kippzonen_smp10_wiring.png",
        "Sheet 3 — Kipp & Zonen SMP10 Smart Pyranometer",
        "Sensor",
        ("kippzonen", "smp10", "smp12", "pyranometer", "sensor"),
    ),
    (
        "wiring_webdynsunpm_kippzonen_rt1.png",
        "Sheet 4 — Kipp & Zonen RT1 Reference Cell & NTC",
        "Sensor",
        ("kippzonen", "rt1", "ntc", "sensor"),
    ),
    (
        "wiring_webdynsunpm_daisy_chain_bus.png",
        "Sheet 5 — Multi-Bus EIA-485 Daisy-Chain Rules",
        "RS-485",
        ("rs485", "bus", "daisy", "serial"),
    ),
    (
        "webdynsunpm_deffilegenerator_pipeline.png",
        "Pipeline — DefFileGenerator to WebdynSunPM Flow",
        "Architecture",
        ("pipeline", "webdyn"),
    ),
    (
        "wiring_meters_chint_huawei_abb.png",
        "Sheet 6 — Smart Meters I (Chint, Huawei, ABB)",
        "Meter",
        ("chint", "dtsu666", "huawei", "abb", "b21", "b23", "b24", "m4m", "meter"),
    ),
    (
        "wiring_meters_industrial_europe.png",
        "Sheet 7 — Industrial Sub-Meters EU (Circutor, Panasonic, Inepro, Schneider)",
        "Meter",
        ("circutor", "panasonic", "akw", "kw8m", "inepro", "pro380", "schneider", "iem", "meter"),
    ),
    (
        "wiring_meters_analyzers_gavazzi_janitza_socomec_acrel.png",
        "Sheet 8 — Analyzers (Carlo Gavazzi, Janitza, Socomec, Acrel, Enerfox)",
        "Meter",
        ("carlogavazzi", "gavazzi", "janitza", "umg", "socomec", "diris", "acrel", "enerfox"),
    ),
    (
        "wiring_sensors_hukseflux_blet_lufft_deltaohm.png",
        "Sheet 9 — Weather Sensors (Hukseflux, Blet, Lufft, IngenieurBuro, DeltaOhm)",
        "Sensor",
        ("hukseflux", "blet", "lufft", "ingenieurburo", "deltaohm", "sensor"),
    ),
    (
        "wiring_inverters_solax_foxess_jema_kostal.png",
        "Sheet 10 — Precision Pinouts (SolaX, FoxESS, Jema, Kostal 8N2)",
        "Inverter",
        ("solax", "foxess", "jema", "kostal", "pikoci", "plenticore"),
    ),
    (
        "wiring_inverters_huawei_abb_schneider_sofar_solis.png",
        "Sheet 11 — String & Central Inverters (Huawei, Schneider, ABB, Sofar, Solis, GoodWe)",
        "Inverter",
        (
            "huawei",
            "schneider",
            "abb",
            "sofar",
            "solis",
            "kehua",
            "kstar",
            "hyxi",
            "goodwe",
            "solplanet",
        ),
    ),
    (
        "wiring_tcp_gateways_bess_lan.png",
        "Sheet 12 — Ethernet TCP :502 Gateways & BESS Dual-LAN",
        "Gateway / BESS",
        (
            "sungrow",
            "solplanet",
            "sma",
            "huawei",
            "smartlogger",
            "abb",
            "x7",
            "dyness",
            "marsrenewable",
            "marsenergy",
        ),
    ),
    (
        "wiring_meters_protection_eu_suite.png",
        "Sheet 13 — EU Sub-Meters & Protection (Eastron, Legrand, Socomec, Lettel, Polier, Siemens)",
        "Meter",
        ("eastron", "sdm630", "legrand", "socomec", "lettel", "polier", "siemens", "monichek"),
    ),
    (
        "wiring_inverters_eu_asia_wmbus.png",
        "Sheet 14 — Extended Inverters, Combiners & WM-Bus (Fronius, Siel, Deye, Delta, Cefem)",
        "Inverter",
        (
            "fronius",
            "siel",
            "deye",
            "delta",
            "goodwe",
            "cefem",
            "greenheiss",
            "refusol",
            "gamesa",
            "webdyn",
        ),
    ),
    (
        "wiring_bess_dyness_mars_x7_foxess.png",
        "Sheet 15 — Utility & C&I BESS Blueprint (Dyness, MarsRenewable, X7, FoxESS, Sigenergy)",
        "Battery / BESS",
        (
            "dyness",
            "marsrenewable",
            "marsenergy",
            "x7",
            "foxess",
            "g_max",
            "sigenergy",
            "sigenstor",
            "battery",
            "bess",
        ),
    ),
    (
        "wiring_inverters_sma_sungrow_plant.png",
        "Sheet 16 — SMA & Sungrow Commercial/Utility PV Plants",
        "Inverter",
        ("sma", "sungrow", "logger1000", "logger3000", "lc300", "tripower", "core1", "datamanager"),
    ),
    (
        "wiring_inverters_solaredge_growatt_kaco_cyberpower.png",
        "Sheet 17 — String Inverters (SolarEdge 115200, Growatt, KACO SunSpec, CyberPower)",
        "Inverter",
        ("solaredge", "growatt", "kaco", "blueplanet", "cyberpower", "cpspv"),
    ),
    (
        "wiring_sensors_kippzonen_dustiq_weather_bus.png",
        "Sheet 18 — Kipp & Zonen Complete Weather & DustIQ Soiling Bus",
        "Sensor",
        ("kippzonen", "dustiq", "smp10", "smp12", "rt1", "soiling", "sensor"),
    ),
    (
        "wiring_evse_smartmeters_io_ct_safety.png",
        "Sheet 19 — EV Chargers (ABB Terra, KEBA P30, HYC), Smart Meters (Shelly, Smappee, Eastron), I/O & CT Safety",
        "EVSE / Meter",
        (
            "abb",
            "terra",
            "keba",
            "kecontact",
            "hypercharger",
            "alpitronic",
            "eastron",
            "shelly",
            "smappee",
            "fronius",
            "smartmeter",
            "webdyn",
            "sens_io",
            "icpdas",
        ),
    ),
    (
        "wiring_webdynsunpm_commissioning_master_matrix.png",
        "Sheet 20 — WebdynSunPM Complete Multi-Bus Commissioning Master Matrix",
        "Reference",
        ("master", "matrix", "commissioning", "webdyn"),
    ),
)


def _wiring_images_root() -> Path:
    return (_library_layout().root / "docs" / "images").resolve()


def _range_wiring_filename(rel_to_production: Path) -> str:
    value = "__".join(rel_to_production.with_suffix("").parts)
    value = re.sub(r"[^A-Za-z0-9._-]+", "_", value)
    digest = hashlib.sha1(value.encode("utf-8"), usedforsecurity=False).hexdigest()[:10]
    return f"{value[:90].rstrip('_')}_{digest}.png"


def _match_hd_plates(
    manufacturer: str, model: str, category: str, images_root: Path
) -> list[WiringPlateItem]:
    haystack = re.sub(r"[^a-z0-9]+", " ", f"{manufacturer} {model} {category}".lower())
    mfg_compact = re.sub(r"[^a-z0-9]+", "", manufacturer.lower())
    scored: list[tuple[int, WiringPlateItem]] = []
    for fname, title, plate_cat, keywords in _HD_WIRING_PLATES_META:
        if not (images_root / fname).is_file():
            continue
        score = 0
        for kw in keywords:
            if mfg_compact and kw == mfg_compact:
                score += 6
            elif kw in haystack:
                score += 3
        if score > 0:
            scored.append(
                (
                    score,
                    WiringPlateItem(
                        filename=fname,
                        title=title,
                        category=plate_cat,
                        image_url=f"/api/wiring/image/plate/{fname}",
                    ),
                )
            )
    scored.sort(key=lambda item: (-item[0], item[1].filename))
    selected = [item for _, item in scored[:3]]
    master_fname = "wiring_webdynsunpm_commissioning_master_matrix.png"
    if (images_root / master_fname).is_file() and all(p.filename != master_fname for p in selected):
        selected.append(
            WiringPlateItem(
                filename=master_fname,
                title="Sheet 20 — WebdynSunPM Complete Multi-Bus Commissioning Master Matrix",
                category="Reference",
                image_url=f"/api/wiring/image/plate/{master_fname}",
            )
        )
    return selected


def _resolve_range_diagram_for_csv(file_path: Path) -> tuple[Path | None, str | None]:
    layout = _library_layout()
    images_ranges_dir = (_wiring_images_root() / "ranges").resolve()
    if not images_ranges_dir.is_dir():
        return None, None
    resolved = file_path.resolve()
    prod_root = layout.production.resolve()
    candidates: list[Path] = []
    if resolved.is_relative_to(prod_root):
        candidates.append(resolved.relative_to(prod_root))
    else:
        # Map definitions/<Manufacturer>/<Range>/WebdynSunPM/<file>.csv to equivalent production key
        defs_root = layout.definitions.resolve()
        if resolved.is_relative_to(defs_root):
            candidates.append(resolved.relative_to(defs_root))
    for rel in candidates:
        png_name = _range_wiring_filename(rel)
        png_path = (images_ranges_dir / png_name).resolve()
        if png_path.is_relative_to(images_ranges_dir) and png_path.is_file():
            return png_path, png_name
    return None, None


def _build_wiring_range_response(file_path: Path) -> WiringRangeResponse:
    file_path = _ensure_library_path_contained(file_path)
    with open(file_path, encoding="utf-8-sig", errors="replace") as f:
        first_line = next((ln.strip() for ln in f if ln.strip()), "")
    cols = first_line.split(";")
    category = cols[1] if len(cols) > 1 and cols[1] else "Other"
    manufacturer = cols[2] if len(cols) > 2 and cols[2] else "Unknown"
    model = cols[3] if len(cols) > 3 and cols[3] else file_path.stem

    png_path, png_name = _resolve_range_diagram_for_csv(file_path)
    hd_plates = _match_hd_plates(manufacturer, model, category, _wiring_images_root())
    return WiringRangeResponse(
        success=True,
        filename=file_path.name,
        manufacturer=manufacturer,
        model=model,
        range_image_url=f"/api/wiring/image/range/{png_name}" if png_name else None,
        range_image_filename=png_name,
        has_range_diagram=png_path is not None,
        hd_plates=hd_plates,
    )


def _build_companion_ini_response(file_path: Path) -> CompanionIniResponse:
    from DefFileGenerator.webdynsun_ini import verify_webdynsun_ini

    file_path = _ensure_library_path_contained(file_path)
    # Identify 64-bit registers in CSV that WebdynSun Classic omits
    omitted_64: list[dict[str, str]] = []
    with open(file_path, encoding="utf-8-sig", errors="replace", newline="") as handle:
        reader = csv.reader(handle, delimiter=";")
        next(reader, None)
        for row in reader:
            if len(row) >= 6 and row[3].strip().upper().startswith(("U64", "I64", "F64")):
                omitted_64.append(
                    {
                        "index": row[0].strip(),
                        "fc": row[1].strip(),
                        "address": row[2].strip(),
                        "data_type": row[3].strip(),
                        "name": row[5].strip(),
                    }
                )

    layout_root = _library_layout().root.resolve()
    ini_path = (file_path.parent.parent / "WebdynSun" / f"{file_path.stem}.ini").resolve()
    if not ini_path.is_relative_to(layout_root) or not ini_path.is_file():
        return CompanionIniResponse(
            success=True,
            filename=file_path.name,
            exists=False,
            omitted_64bit_registers=omitted_64[:100],
        )

    verified, issues = verify_webdynsun_ini(ini_path)
    raw_text = ini_path.read_text(encoding="utf-8-sig", errors="replace")

    requests_rows: list[dict[str, str]] = []
    variables_rows: list[dict[str, str]] = []
    section = ""
    for line in raw_text.splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith("#"):
            continue
        if stripped == "}":
            section = ""
            continue
        if stripped.endswith("={"):
            section = stripped[:-2].strip()
            continue
        if stripped.startswith("[") and stripped.endswith("]"):
            section = stripped[1:-1].strip()
            continue
        parts = stripped.split(";")
        if section == "Modbus_RequestsTables" and len(parts) >= 8 and parts[0].isdigit():
            requests_rows.append(
                {
                    "reqIndex": parts[0],
                    "reqName": parts[1],
                    "reqReadFctCode": parts[2],
                    "reqWriteFctCode": parts[3],
                    "reqStartRegister": parts[4],
                    "reqNbRegisters": parts[5],
                    "reqEnableReading": parts[6],
                    "reqEnableWriting": parts[7],
                }
            )
        elif section == "Modbus_VariablesTables" and len(parts) >= 12 and parts[0].isdigit():
            variables_rows.append(
                {
                    "varIndex": parts[0],
                    "varReqIndex": parts[1],
                    "varName": parts[2],
                    "varType": parts[3],
                    "varSigned": parts[4],
                    "varPosition": parts[5],
                    "coeffA": parts[8],
                    "coeffB": parts[9],
                    "unit": parts[10],
                    "varAction": parts[11],
                }
            )

    preview_lines = raw_text.splitlines()[:120]
    return CompanionIniResponse(
        success=True,
        filename=file_path.name,
        exists=True,
        ini_filename=ini_path.name,
        verified=verified,
        issues=issues[:100],
        request_count=len(requests_rows),
        variable_count=len(variables_rows),
        requests=requests_rows[:250],
        variables=variables_rows[:250],
        omitted_64bit_registers=omitted_64[:100],
        raw_preview="\n".join(preview_lines),
    )


def _build_paired_bundle_bytes(file_path: Path) -> tuple[bytes, str]:
    file_path = _ensure_library_path_contained(file_path)
    layout_root = _library_layout().root.resolve()
    stem = file_path.stem
    safe_stem = re.sub(r"[^A-Za-z0-9._-]+", "_", stem).strip("_") or "definition"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.write(file_path, arcname=f"WebdynSunPM/{file_path.name}")
        ini_path = (file_path.parent.parent / "WebdynSun" / f"{stem}.ini").resolve()
        if ini_path.is_relative_to(layout_root) and ini_path.is_file():
            archive.write(ini_path, arcname=f"WebdynSun/{ini_path.name}")
        range_notes = (file_path.parent.parent / "NOTES.md").resolve()
        if range_notes.is_relative_to(layout_root) and range_notes.is_file():
            archive.write(range_notes, arcname="sources/NOTES.md")
        src_dir = file_path.parent.parent / "sources"
        for doc_name in ("NOTES.md", "README.md"):
            if doc_name == "NOTES.md" and range_notes.is_file():
                continue
            doc_path = (src_dir / doc_name).resolve()
            if doc_path.is_relative_to(layout_root) and doc_path.is_file():
                archive.write(doc_path, arcname=f"sources/{doc_name}")
        png_path, _ = _resolve_range_diagram_for_csv(file_path)
        if png_path is not None and png_path.is_file():
            archive.write(png_path, arcname=f"wiring/{safe_stem}_wiring.png")
    return buf.getvalue(), f"{safe_stem}_webdyn_bundle.zip"


@app.get("/api/wiring/plates", response_model=WiringPlatesCatalogResponse)
async def list_wiring_plates() -> WiringPlatesCatalogResponse:
    """Lists all high-resolution CAD hardware wiring plates available in docs/images/."""

    def _collect() -> WiringPlatesCatalogResponse:
        images_root = _wiring_images_root()
        items = [
            WiringPlateItem(
                filename=fname,
                title=title,
                category=category,
                image_url=f"/api/wiring/image/plate/{fname}",
            )
            for fname, title, category, _ in _HD_WIRING_PLATES_META
            if (images_root / fname).is_file()
        ]
        return WiringPlatesCatalogResponse(success=True, count=len(items), plates=items)

    return await run_in_threadpool(_collect)


@app.get("/api/wiring/image/{kind}/{image_name}")
def get_wiring_image(kind: Literal["range", "plate"], image_name: str) -> FileResponse:
    """Safely serves a verified PNG wiring diagram from docs/images/ or docs/images/ranges/."""
    if ".." in image_name or not _WIRING_IMAGE_NAME_RE.fullmatch(image_name):
        raise HTTPException(status_code=400, detail="Invalid wiring diagram image filename.")
    images_root = _wiring_images_root()
    base_dir = (images_root / "ranges").resolve() if kind == "range" else images_root
    candidate = (base_dir / image_name).resolve()
    if not candidate.is_relative_to(base_dir) or not candidate.is_file():
        raise HTTPException(status_code=404, detail="Wiring diagram image not found.")
    return FileResponse(
        candidate,
        media_type="image/png",
        headers={"Cache-Control": "public, max-age=3600"},
    )


@app.get("/api/library/{filename}/wiring", response_model=WiringRangeResponse)
async def inspect_library_wiring(
    filename: str, source: LibrarySource | None = None, relative_path: str | None = None
) -> WiringRangeResponse:
    """Returns per-range wiring topology diagram metadata and matching HD CAD atlas plates."""
    file_path = await run_in_threadpool(
        _resolve_library_definition, filename, source, relative_path
    )
    return await run_in_threadpool(_build_wiring_range_response, file_path)


@app.get("/api/library/{filename}/companion-ini", response_model=CompanionIniResponse)
async def inspect_library_companion_ini(
    filename: str, source: LibrarySource | None = None, relative_path: str | None = None
) -> CompanionIniResponse:
    """Returns parsed WebdynSun Classic .ini request/variable tables and 64-bit omission diagnostics."""
    file_path = await run_in_threadpool(
        _resolve_library_definition, filename, source, relative_path
    )
    return await run_in_threadpool(_build_companion_ini_response, file_path)


@app.get("/api/library/{filename}/bundle")
async def download_library_bundle(
    filename: str, source: LibrarySource | None = None, relative_path: str | None = None
) -> Response:
    """Downloads a paired deployment ZIP (.csv + companion .ini + sources notes + wiring overview)."""
    file_path = await run_in_threadpool(
        _resolve_library_definition, filename, source, relative_path
    )
    zip_bytes, zip_name = await run_in_threadpool(_build_paired_bundle_bytes, file_path)
    return Response(
        content=zip_bytes,
        media_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="{zip_name}"'},
    )


def _sanitize_revalidate_field(val: Any) -> str:
    """Sanitize user-edited definition fields against formula injection and CSV delimiter corruption."""
    if val is None:
        return ""
    if isinstance(val, (int, float)):
        return Generator.sanitize_csv_field(val)
    flat = str(val).replace(";", " ").replace("\r\n", " ").replace("\r", " ").replace("\n", " ")
    sanitized = Generator.sanitize_csv_field(flat)
    return sanitized.replace(";", " ").replace("\r", " ").replace("\n", " ")


def _edit_coefficient(value: str | float, field: str, index: int) -> str:
    try:
        numeric = float(value)
    except (ValueError, OverflowError):
        numeric = math.nan
    if not math.isfinite(numeric):
        raise HTTPException(status_code=400, detail=f"Register {index} requires a finite {field}.")
    if numeric == 0 and re.search(r"[1-9]", str(value).lower().split("e")[0]):
        raise HTTPException(
            status_code=400, detail=f"Register {index} has an out-of-range {field}."
        )
    formatted = f"{numeric:.6f}"
    return formatted if float(formatted) == numeric else str(numeric)


@app.post("/api/definition/revalidate", response_model=RevalidateDefinitionResponse)
def revalidate_definition(
    payload: RevalidateDefinitionRequest,
) -> RevalidateDefinitionResponse:
    """Revalidates user-edited definition registers against Apollo 5 Pillars and returns updated CSV."""
    if not payload.registers:
        raise HTTPException(status_code=400, detail="No registers provided in definition.")
    if len(payload.registers) > MAX_WEB_REGISTERS:
        raise HTTPException(
            status_code=400,
            detail=f"Definition exceeds maximum allowed {MAX_WEB_REGISTERS} registers.",
        )

    safe_filename = _sanitize_upload_filename(payload.filename, allow_basename=True)
    if not safe_filename.lower().endswith(".csv"):
        safe_filename = _sanitize_upload_filename(safe_filename + ".csv")

    protocol = _sanitize_revalidate_field(payload.protocol)
    category = _sanitize_revalidate_field(payload.category)
    manufacturer = _sanitize_revalidate_field(payload.manufacturer)
    model = _sanitize_revalidate_field(payload.model)

    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=";", lineterminator="\r\n")
    writer.writerow([protocol, category, manufacturer, model, "", "", "", "", "", "", ""])

    for idx, reg in enumerate(payload.registers, start=1):
        writer.writerow(
            [
                idx,
                _sanitize_revalidate_field(reg.reg_type),
                _sanitize_revalidate_field(reg.address),
                _sanitize_revalidate_field(reg.data_type),
                _sanitize_revalidate_field(reg.operation),
                _sanitize_revalidate_field(reg.name),
                _sanitize_revalidate_field(reg.tag),
                _edit_coefficient(reg.factor, "factor", idx),
                _edit_coefficient(reg.offset, "offset", idx),
                _sanitize_revalidate_field(reg.unit),
                _sanitize_revalidate_field(reg.action),
            ]
        )

    csv_content = buf.getvalue()

    with tempfile.TemporaryDirectory() as temp_dir:
        temp_dir_real = os.path.realpath(temp_dir)
        temp_file_real = os.path.realpath(os.path.join(temp_dir_real, safe_filename))
        if os.path.commonpath([temp_dir_real, temp_file_real]) != temp_dir_real:
            raise HTTPException(status_code=400, detail="Invalid filename provided.")

        with open(temp_file_real, "wb") as f:
            f.write(csv_content.encode("utf-8"))

        if payload.auto_tag:
            try:
                from DefFileGenerator.knowledge_miner import enrich_definition_file

                enrich_definition_file(
                    temp_file_real, temp_file_real, equipment_type=payload.category
                )
                with open(temp_file_real, encoding="utf-8-sig", newline="") as f:
                    csv_content = f.read()
            except Exception as e:
                logger.warning("Auto-tagging during revalidation error: %s", e)

        from DefFileGenerator.production_governor import verify_file_pillars

        pillars_valid, pillar_issues = verify_file_pillars(Path(temp_file_real))

        report = Generator().validate_csv_detailed(temp_file_real, strict=True, strict_overlap=True)
        preview_rows = definition_preview(csv_content, limit=500)

        pillars_status = _classify_pillar_issues(pillar_issues)

        return RevalidateDefinitionResponse(
            success=True,
            is_valid=pillars_valid and report.is_valid,
            filename=safe_filename,
            register_count=report.register_count,
            issues=pillar_issues
            + [iss.message for iss in report.issues if iss.severity == "ERROR"],
            pillars=pillars_status,
            csv_content=csv_content,
            preview=preview_rows,
        )


@app.post("/api/sunspec/evaluate", response_model=SunSpecEvaluateResponse)
async def sunspec_evaluate(
    file: UploadFile | None = File(None),
    query: str = Form(""),
    mode: str = Form("auto"),
    manufacturer: str = Form(""),
    model: str = Form(""),
    category: str = Form("Inverter"),
    base_address: int = Form(40000),
    mppt_ports: int = Form(0),
) -> SunSpecEvaluateResponse:
    """Evaluates whether an equipment or documentation qualifies for SunSpec generation."""
    from DefFileGenerator.sunspec import SunSpecCliMode, SunSpecRelevanceEvaluator

    evaluator = SunSpecRelevanceEvaluator()
    input_path = None
    raw_text = query.strip() if query.strip() else None

    if not (0 <= base_address <= 65535):
        raise HTTPException(status_code=400, detail="base_address must be between 0 and 65535.")
    if not (0 <= mppt_ports <= 64):
        raise HTTPException(status_code=400, detail="mppt_ports must be between 0 and 64.")

    async with _upload_workspace() as temp_dir:
        if file and file.filename:
            safe_name = _sanitize_upload_filename(file.filename)
            input_path = os.path.join(temp_dir, safe_name)
            await _save_upload(file, input_path)

        mode_enum = (
            SunSpecCliMode(mode.lower())
            if mode in ("auto", "force", "off")
            else SunSpecCliMode.AUTO
        )
        decision = await run_in_threadpool(
            evaluator.evaluate,
            source_path=input_path,
            raw_text=raw_text,
            cli_mode=mode_enum,
            manufacturer=manufacturer or None,
            model=model or None,
            category=category or None,
            forced_base_address=base_address,
            forced_ports=mppt_ports if mppt_ports > 0 else None,
        )

        target_items = [
            SunSpecTargetItem(
                prefix=t.prefix,
                manufacturer=t.manufacturer,
                model_name=t.model_name,
                profile=t.profile.value,
                topology=t.topology.value,
                model_ids=t.model_ids,
                base_address=t.base_address,
                common_model_length=t.common_model_length,
                functional_scope=t.functional_scope,
                filename=t.output_filename or t.get_default_filename(),
            )
            for t in decision.targets
        ]

        return SunSpecEvaluateResponse(
            success=True,
            should_generate=decision.should_generate,
            is_skipped=decision.is_skipped,
            is_forced=decision.is_forced,
            reason=decision.reason,
            detected_models=decision.detected_models,
            detected_profiles=[p.value for p in decision.detected_profiles],
            targets=target_items,
        )


@app.post("/api/sunspec/generate", response_model=SunSpecGenerateResponse)
def sunspec_generate(payload: SunSpecGenerateRequest) -> SunSpecGenerateResponse:
    """Generates a certified 5-Pillars WebdynSunPM definition from SunSpec models."""
    from DefFileGenerator.sunspec import (
        SunSpecDefinitionGenerator,
        SunSpecGenerationTarget,
        SunSpecProfileGeneration,
        SunSpecTopology,
    )

    prefix_map = {"Inverter": "INV", "Meter": "MET", "Battery": "BAT"}
    if (
        len(set(payload.model_ids)) != len(payload.model_ids)
        or not 0 <= payload.base_address <= 65535
        or not 0 <= payload.mppt_ports <= 64
    ):
        raise HTTPException(400, "Invalid SunSpec parameters")
    prefix = prefix_map.get(payload.category, "INV")

    def _normalize_enum_key(raw: str) -> str:
        return raw.strip().lower().replace("_", "").replace("-", "").replace(" ", "")

    profile_map = {
        _normalize_enum_key(key): prof
        for prof in SunSpecProfileGeneration
        for key in (prof.value, prof.name)
    }
    profile_key = _normalize_enum_key(payload.profile)
    if profile_key in profile_map:
        profile_enum = profile_map[profile_key]
    elif "700" in profile_key:
        profile_enum = SunSpecProfileGeneration.DER700
    else:
        profile_enum = SunSpecProfileGeneration.LEGACY

    topology_map: dict[str, SunSpecTopology] = {
        _normalize_enum_key(key): topo
        for topo in SunSpecTopology
        for key in (topo.value, topo.name)
    }
    topology_map.update(
        {
            "single": SunSpecTopology.SINGLE_PHASE,
            "1phase": SunSpecTopology.SINGLE_PHASE,
            "split": SunSpecTopology.SPLIT_PHASE,
            "2phase": SunSpecTopology.SPLIT_PHASE,
            "three": SunSpecTopology.THREE_PHASE,
            "3phase": SunSpecTopology.THREE_PHASE,
            "delta": SunSpecTopology.THREE_PHASE_DELTA,
            "3phasedelta": SunSpecTopology.THREE_PHASE_DELTA,
        }
    )
    topology_key = _normalize_enum_key(payload.topology)
    topology_enum = topology_map.get(topology_key, SunSpecTopology.THREE_PHASE)

    if not (0 <= payload.base_address <= 65535):
        raise HTTPException(status_code=400, detail="base_address must be between 0 and 65535.")
    if payload.common_model_len not in (65, 66):
        raise HTTPException(status_code=400, detail="common_model_len must be 65 or 66.")
    if not (0 <= payload.mppt_ports <= 64):
        raise HTTPException(status_code=400, detail="mppt_ports must be between 0 and 64.")
    if len(payload.model_ids) > 32:
        raise HTTPException(status_code=400, detail="Too many SunSpec model_ids (max 32).")

    models = payload.model_ids
    if not models:
        models = [1, 701, 702] if profile_enum == SunSpecProfileGeneration.DER700 else [1, 103]
    if 103 in models and 701 in models:
        raise HTTPException(
            status_code=400,
            detail="Conflicting SunSpec profiles: Model 103 (Legacy) and Model 701 (DER700) cannot be mixed in one file.",
        )

    target = SunSpecGenerationTarget(
        prefix=prefix,
        manufacturer=payload.manufacturer,
        model_name=payload.model,
        profile=profile_enum,
        topology=topology_enum,
        model_ids=models,
        base_address=payload.base_address,
        common_model_length=payload.common_model_len,
        repeating_counts={160: payload.mppt_ports, 714: payload.mppt_ports}
        if payload.mppt_ports > 0
        else {},
    )

    with tempfile.TemporaryDirectory() as temp_dir:
        generator = SunSpecDefinitionGenerator()
        try:
            result = generator.generate(target, output_dir=temp_dir, force_overwrite=True)
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from None

        if not result.output_path.is_file():
            detail = (
                "; ".join(result.issues)
                if result.issues
                else "SunSpec generation produced no output."
            )
            raise HTTPException(status_code=400, detail=detail)

        with open(result.output_path, encoding="utf-8-sig", newline="") as f:
            csv_content = f.read()

        preview_rows = definition_preview(csv_content, limit=500)

        return SunSpecGenerateResponse(
            success=True,
            filename=result.output_path.name,
            register_count=result.register_count,
            is_valid=result.is_valid,
            issues=result.issues,
            csv_content=csv_content,
            preview=preview_rows,
        )


@app.get("/api/library/{filename}")
def download_library_file(
    filename: str, source: LibrarySource | None = None, relative_path: str | None = None
) -> FileResponse:
    """Downloads a definition CSV from the production or Definitions library."""
    file_path = _resolve_library_definition(filename, source, relative_path)
    return FileResponse(
        file_path,
        media_type="text/csv",
        filename=file_path.name,
    )


@app.post("/api/pillars", response_model=PillarsResponse)
async def check_pillars(file: UploadFile = File(...)) -> PillarsResponse:
    """Evaluates an uploaded CSV definition file against the 5 Apollo Production Pillars."""
    safe_filename = _sanitize_upload_filename(file.filename)
    ext = os.path.splitext(safe_filename)[1].lower()
    if ext not in {".csv", ".txt"}:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file format '{ext}'. 5-Pillar check requires a CSV definition file (.csv, .txt).",
        )

    async with _upload_workspace() as temp_dir:
        input_path = os.path.join(temp_dir, safe_filename)
        await _save_upload(file, input_path)

        def _verify():
            from pathlib import Path

            from DefFileGenerator.production_governor import verify_file_pillars

            is_valid, issues = verify_file_pillars(Path(input_path))
            pillars_status = _classify_pillar_issues(issues)
            reg_count = 0
            with open(input_path, encoding="utf-8", errors="ignore") as fp:
                reg_count = max(0, sum(1 for line in fp if line.strip()) - 1)

            return {
                "success": True,
                "filename": safe_filename,
                "is_valid": is_valid,
                "issues": issues,
                "pillars": pillars_status,
                "register_count": reg_count,
                "stats": {
                    "total_issues": len(issues),
                    "passed_pillars": sum(1 for v in pillars_status.values() if v),
                    "total_pillars": len(pillars_status),
                },
            }

        result = await run_in_threadpool(_verify)
        return PillarsResponse(**result)


@app.get("/api/audit-trail")
def get_audit_trail(limit: int = 50) -> list[dict[str, Any]]:
    """Returns the latest operational audit records from the immutable audit trail."""
    if limit <= 0:
        return []
    safe_limit = min(limit, 1000)
    log_path = os.path.abspath(
        os.path.join(os.path.dirname(__file__), "..", "logs", "audit_trail", "audit_log.jsonl")
    )
    if not os.path.exists(log_path):
        return []

    events: list[dict[str, Any]] = []
    try:
        with open(log_path, encoding="utf-8") as f:
            for line in f:
                if line.strip():
                    events.append(json.loads(line))
        return list(reversed(events[-safe_limit:]))
    except Exception as e:
        logger.warning("Could not read audit log: %s", e)
        return []


@app.get("/api/knowledge-stats")
def get_knowledge_stats() -> dict[str, Any]:
    """Returns statistics from the semantic dataset knowledge base."""
    kb_path = os.path.abspath(
        os.path.join(os.path.dirname(__file__), "..", "DefFileGenerator", "dataset_knowledge.json")
    )
    if not os.path.exists(kb_path):
        return {"total_mappings": 0, "unique_tags": 0}

    try:
        with open(kb_path, encoding="utf-8") as f:
            data = json.load(f)
        mappings = data.get("name_to_tag", {})
        unique_tags = set(mappings.values())
        return {
            "total_mappings": len(mappings),
            "unique_tags": len(unique_tags),
            "schema_version": data.get("schema_version", "1.0.0"),
            "last_updated": data.get("last_updated", ""),
        }
    except Exception as e:
        logger.warning("Could not read knowledge stats: %s", e)
        return {"total_mappings": 0, "unique_tags": 0}


_WORKSPACE_ROOT = Path(__file__).resolve().parent.parent


def _confine_path(raw_path: str, *, allow_temp: bool = False) -> str:
    """Resolve raw_path and ensure it stays within WORKSPACE_DIR (or temp dir if allowed)."""
    if (
        not raw_path
        or "\x00" in raw_path
        or raw_path.startswith("\\\\")
        or ".." in Path(raw_path).parts
    ):
        raise HTTPException(status_code=400, detail="Invalid or unsafe path.")
    candidate = Path(raw_path)
    if not candidate.is_absolute():
        candidate = _WORKSPACE_ROOT / candidate
    resolved = candidate.resolve()
    allowed_roots = [_WORKSPACE_ROOT.resolve()]
    if allow_temp:
        allowed_roots.append(Path(tempfile.gettempdir()).resolve())
    if not any(resolved == root or root in resolved.parents for root in allowed_roots):
        raise HTTPException(status_code=403, detail="Path outside allowed workspace boundaries.")
    return str(resolved)


def _validate_commit_id(commit_id: str) -> str:
    if (
        not commit_id
        or any(c in commit_id for c in "/\\..\x00")
        or not commit_id.replace("-", "").replace("_", "").isalnum()
    ):
        raise HTTPException(status_code=400, detail="Invalid commit identifier.")
    return commit_id


def _get_version_control():
    from DefFileGenerator.version_manager import DefinitionVersionControl

    return DefinitionVersionControl(repo_root=_WORKSPACE_ROOT)


@app.get("/api/versions")
def get_version_history(limit: int = 50, file_name: str | None = None) -> list[dict[str, Any]]:
    """Returns the version control commit history log."""
    if limit <= 0:
        return []
    safe_limit = min(limit, 1000)
    vc = _get_version_control()
    return vc.log(limit=safe_limit, file_name=file_name)


@app.get("/api/versions/{commit_id}")
def get_version_commit(commit_id: str) -> dict[str, Any]:
    """Returns detailed metadata and file manifest for a specific commit."""
    _validate_commit_id(commit_id)
    vc = _get_version_control()
    try:
        commit = vc.get_commit(commit_id)
        return commit.to_dict()
    except KeyError:
        raise HTTPException(status_code=404, detail=f"Commit {commit_id} not found") from None


@app.get("/api/versions/{commit_id}/diff")
def get_version_diff(
    commit_id: str, target: str | None = None, file_name: str | None = None
) -> dict[str, Any]:
    """Returns semantic diff of registers between commits."""
    _validate_commit_id(commit_id)
    if target is not None:
        _validate_commit_id(target)
    vc = _get_version_control()
    try:
        return vc.diff(commit_id_a=commit_id, commit_id_b=target, file_name=file_name)
    except KeyError as e:
        raise HTTPException(status_code=404, detail=str(e)) from e


@app.post("/api/versions/commit")
def create_version_commit(payload: CommitRequest) -> dict[str, Any]:
    """Creates a new version commit snapshot."""
    safe_path = _confine_path(payload.path, allow_temp=True)
    vc = _get_version_control()
    tags = [t.strip() for t in payload.tag.split(",") if t.strip()] if payload.tag else None
    try:
        commit = vc.commit(
            source_dir=safe_path,
            message=payload.message,
            author=payload.author or "Web API User",
            tags=tags,
        )
        return commit.to_dict()
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e)) from e


@app.post("/api/versions/restore")
def restore_version_commit(payload: RestoreRequest) -> dict[str, Any]:
    """Restores definitions from a past commit."""
    _validate_commit_id(payload.commit_id)
    safe_target = _confine_path(payload.target_dir, allow_temp=True)
    vc = _get_version_control()
    try:
        restored = vc.restore(
            commit_id=payload.commit_id,
            target_dir=safe_target,
            file_name=payload.file_name,
        )
        return {
            "success": True,
            "commit_id": payload.commit_id,
            "target_dir": payload.target_dir,
            "restored_count": len(restored),
            "restored_files": [f.name for f in restored[:100]],
        }
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e)) from e


@app.get("/api/duplicates")
def get_duplicates_report(path: str = "production") -> dict[str, Any]:
    """Returns comprehensive duplicate detection analysis."""
    safe_path = _confine_path(path, allow_temp=True)
    from DefFileGenerator.duplicate_detector import DuplicateDetector

    detector = DuplicateDetector(safe_path)
    report = detector.scan()
    return report.to_dict()


@app.post("/api/discovery/lookup", response_model=DiscoveryResponse)
async def discovery_lookup(payload: DiscoveryLookupRequest) -> DiscoveryResponse:
    """
    Executes autonomous equipment Modbus discovery, document acquisition,
    table extraction, semantic normalization, and target CSV generation.
    """
    clean_query = payload.query.strip()
    if not clean_query:
        raise HTTPException(status_code=400, detail="Equipment query cannot be empty.")

    from DefFileGenerator.discovery.orchestrator import WorkflowOrchestrator

    target_enum = _parse_discovery_target(payload.get_target())
    orchestrator = WorkflowOrchestrator()

    result = await orchestrator.run(
        query=clean_query,
        target=target_enum,
        enable_ocr=payload.get_enable_ocr(),
    )

    preview_rows: list[dict[str, Any]] = []
    if result.model and result.model.registers:
        for reg in result.model.registers[:100]:
            preview_rows.append(
                {
                    "Address": reg.address,
                    "Name": reg.name,
                    "Tag": reg.canonical_sunpm_tag or "",
                    "Type": reg.data_type.value,
                    "Factor": reg.factor,
                    "Offset": reg.offset,
                    "Unit": reg.unit,
                    "Action": reg.action_code,
                }
            )

    return DiscoveryResponse(
        success=result.success,
        status=result.status.value,
        query=result.query,
        manufacturer=result.identity.manufacturer if result.identity else None,
        model=result.identity.exact_model if result.identity else None,
        document_title=result.document.title if result.document else None,
        document_url=result.document.source_url if result.document else None,
        document_sha256=result.fetch.sha256 if result.fetch else None,
        register_count=len(result.model.registers) if result.model else 0,
        csv_content=result.csv_content,
        evidence_report=result.evidence_report,
        error_message=result.error_message,
        preview=preview_rows,
        identity=result.identity.model_dump() if result.identity else None,
        document=result.document.model_dump() if result.document else None,
        fetch={"sha256": result.fetch.sha256, "outcome": result.fetch.outcome.value}
        if result.fetch
        else None,
        validation={
            "status": result.validation.status.value,
            "pillar_statuses": result.validation.pillar_statuses,
        }
        if result.validation
        else None,
    )


@app.post("/api/discovery/upload", response_model=DiscoveryResponse)
async def discovery_upload(
    file: UploadFile = File(...),
    query: str = Form(""),
    target: str = Form("webdyn_sunpm"),
    target_format: str = Form(""),
    enable_ocr: bool = Form(True),
    ocr_fallback: bool | None = Form(None),
) -> DiscoveryResponse:
    """
    Manual document upload fallback for the autonomous discovery pipeline.
    """
    safe_filename = _sanitize_upload_filename(file.filename)
    ext = os.path.splitext(safe_filename)[1].lower()
    allowed_exts = {".pdf", ".xlsx", ".xlsm", ".csv", ".tsv", ".xml", ".json"}
    if ext not in allowed_exts:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file type '{ext}'. Allowed: PDF, Excel, CSV, TSV, XML, JSON.",
        )

    target_enum = _parse_discovery_target(target_format or target)
    chunks = bytearray()
    try:
        while True:
            chunk = await file.read(UPLOAD_CHUNK_BYTES)
            if not chunk:
                break
            if len(chunks) + len(chunk) > MAX_UPLOAD_BYTES:
                raise HTTPException(
                    status_code=413,
                    detail=f"Uploaded file exceeds the {MAX_UPLOAD_BYTES // (1024 * 1024)} MiB limit.",
                )
            chunks.extend(chunk)
    finally:
        await file.close()
    file_bytes = bytes(chunks)
    effective_query = query.strip()
    effective_ocr = ocr_fallback if ocr_fallback is not None else enable_ocr

    from DefFileGenerator.discovery.orchestrator import WorkflowOrchestrator

    orchestrator = WorkflowOrchestrator()

    result = await orchestrator.run(
        query=effective_query,
        target=target_enum,
        enable_ocr=effective_ocr,
        override_file_bytes=file_bytes,
        override_filename=safe_filename,
    )

    preview_rows: list[dict[str, Any]] = []
    if result.model and result.model.registers:
        for reg in result.model.registers[:100]:
            preview_rows.append(
                {
                    "Address": reg.address,
                    "Name": reg.name,
                    "Tag": reg.canonical_sunpm_tag or "",
                    "Type": reg.data_type.value,
                    "Factor": reg.factor,
                    "Offset": reg.offset,
                    "Unit": reg.unit,
                    "Action": reg.action_code,
                }
            )

    return DiscoveryResponse(
        success=result.success,
        status=result.status.value,
        query=result.query,
        manufacturer=result.identity.manufacturer if result.identity else None,
        model=result.identity.exact_model if result.identity else None,
        document_title=result.document.title if result.document else None,
        document_url=result.document.source_url if result.document else None,
        document_sha256=result.fetch.sha256 if result.fetch else None,
        register_count=len(result.model.registers) if result.model else 0,
        csv_content=result.csv_content,
        evidence_report=result.evidence_report,
        error_message=result.error_message,
        preview=preview_rows,
        identity=result.identity.model_dump() if result.identity else None,
        document=result.document.model_dump() if result.document else None,
        fetch={"sha256": result.fetch.sha256, "outcome": result.fetch.outcome.value}
        if result.fetch
        else None,
        validation={
            "status": result.validation.status.value,
            "pillar_statuses": result.validation.pillar_statuses,
        }
        if result.validation
        else None,
    )


def _parse_discovery_target(target: str) -> ExportTarget:
    try:
        return ExportTarget(target)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail="Unknown discovery target.") from exc


# Serve static web frontend assets
static_dir = os.path.join(os.path.dirname(__file__), "static")
if os.path.exists(static_dir):
    app.mount("/static", StaticFiles(directory=static_dir), name="static")


@app.get("/")
def read_root():
    index_path = os.path.join(static_dir, "index.html")
    if os.path.exists(index_path):
        return FileResponse(index_path)
    return {"message": "WebdynSunPM API server running. Frontend assets not found."}


def run_server(host: str = "127.0.0.1", port: int = 8000, open_browser: bool = False) -> None:
    """
    Launch the WebdynSunPM Studio web application with uvicorn.

    Args:
        host: Host address to bind the server to (default: 127.0.0.1).
        port: Port number to listen on (default: 8000).
        open_browser: Whether to automatically launch the default browser.
    """
    import threading
    import webbrowser

    import uvicorn

    url = f"http://{host}:{port}"
    print("\n" + "=" * 80)
    print(f"  WebdynSunPM Studio & Apollo Definition Generator v{__version__}")
    print(f"  * Local Web Interface : {url}")
    print(f"  * Interactive API Docs: {url}/docs")
    print(f"  * OpenAPI Schema JSON : {url}/openapi.json")
    print("=" * 80 + "\n")

    if open_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()

    uvicorn.run("web.app:app", host=host, port=port, reload=False)


def run_server_cli() -> None:
    """CLI entry point for running the web application server."""
    import argparse

    parser = argparse.ArgumentParser(description="Launch WebdynSunPM Studio Web Application")
    parser.add_argument(
        "--host", default="127.0.0.1", help="Host address to bind to (default: 127.0.0.1)"
    )
    parser.add_argument(
        "-p", "--port", type=int, default=8000, help="Port to listen on (default: 8000)"
    )
    parser.add_argument(
        "--open", action="store_true", help="Automatically open browser on server startup"
    )
    args = parser.parse_args()
    run_server(host=args.host, port=args.port, open_browser=args.open)


if __name__ == "__main__":
    run_server_cli()
