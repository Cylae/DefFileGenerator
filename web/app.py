#!/usr/bin/env python3
"""
FastAPI Web Backend for WebdynSunPM DefFileGenerator.

Provides REST API endpoints for converting register documentation files
and validating definition files, completely decoupled from the core generator.
"""

import csv
import io
import json
import logging
import math
import os
import re
import sys
import tempfile
import threading
import weakref
from collections import deque
from collections.abc import AsyncGenerator
from contextlib import asynccontextmanager
from dataclasses import dataclass
from itertools import islice
from pathlib import Path
from typing import Any

import anyio

# Inject parent directory to import core modules cleanly
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from fastapi import FastAPI, File, Form, HTTPException, UploadFile  # noqa: E402
from fastapi.concurrency import run_in_threadpool  # noqa: E402
from fastapi.middleware.cors import CORSMiddleware  # noqa: E402
from fastapi.responses import FileResponse  # noqa: E402
from fastapi.staticfiles import StaticFiles  # noqa: E402

from DefFileGenerator import version_manager as _version_manager  # noqa: E402
from DefFileGenerator._version import __version__  # noqa: E402
from DefFileGenerator.def_gen import (  # noqa: E402
    Generator,
    GeneratorConfig,
    ValidationReport,
    peek_generator,
    run_generator,
)
from DefFileGenerator.extractor import Extractor  # noqa: E402
from DefFileGenerator.io_utils import (  # noqa: E402
    definition_preview,
    iter_definition_csvs,
)
from DefFileGenerator.project_layout import ProjectLayout  # noqa: E402
from web.middleware import (  # noqa: E402
    MAX_EDIT_BYTES as MAX_EDIT_BYTES,
)
from web.middleware import (  # noqa: E402
    MAX_MULTIPART_OVERHEAD_BYTES as MAX_MULTIPART_OVERHEAD_BYTES,
)
from web.middleware import (  # noqa: E402
    MAX_UPLOAD_BYTES as MAX_UPLOAD_BYTES,
)
from web.middleware import (  # noqa: E402
    MAX_WEB_REGISTERS as MAX_WEB_REGISTERS,
)
from web.middleware import (  # noqa: E402
    UPLOAD_CHUNK_BYTES as UPLOAD_CHUNK_BYTES,
)
from web.middleware import (  # noqa: E402
    UPLOAD_PATHS as UPLOAD_PATHS,
)
from web.middleware import (  # noqa: E402
    BrowserSecurityMiddleware as BrowserSecurityMiddleware,
)
from web.middleware import (  # noqa: E402
    UploadBodyLimitMiddleware as UploadBodyLimitMiddleware,
)
from web.middleware import (  # noqa: E402
    UploadRoute as UploadRoute,
)
from web.middleware import (  # noqa: E402
    _classify_pillar_issues as _classify_pillar_issues,
)
from web.middleware import (  # noqa: E402
    _sanitize_upload_filename as _sanitize_upload_filename,
)
from web.schemas import (  # noqa: E402
    AuditResponse as AuditResponse,
)
from web.schemas import (  # noqa: E402
    CatalogEntryItem as CatalogEntryItem,
)
from web.schemas import (  # noqa: E402
    CatalogSearchResponse as CatalogSearchResponse,
)
from web.schemas import (  # noqa: E402
    CatalogVerifyIssueItem as CatalogVerifyIssueItem,
)
from web.schemas import (  # noqa: E402
    CatalogVerifyResponse as CatalogVerifyResponse,
)
from web.schemas import (  # noqa: E402
    CommitRequest as CommitRequest,
)
from web.schemas import (  # noqa: E402
    CompanionIniResponse as CompanionIniResponse,
)
from web.schemas import (  # noqa: E402
    ConvertResponse as ConvertResponse,
)
from web.schemas import (  # noqa: E402
    DiscoveryLookupRequest as DiscoveryLookupRequest,
)
from web.schemas import (  # noqa: E402
    DiscoveryResponse as DiscoveryResponse,
)
from web.schemas import (  # noqa: E402
    HealthResponse as HealthResponse,
)
from web.schemas import (  # noqa: E402
    InspectResponse as InspectResponse,
)
from web.schemas import (  # noqa: E402
    LibraryItem as LibraryItem,
)
from web.schemas import (
    LibrarySource as LibrarySource,
)
from web.schemas import (  # noqa: E402
    PillarsResponse as PillarsResponse,
)
from web.schemas import (  # noqa: E402
    RegisterEditItem as RegisterEditItem,
)
from web.schemas import (  # noqa: E402
    RestoreRequest as RestoreRequest,
)
from web.schemas import (  # noqa: E402
    RevalidateDefinitionRequest as RevalidateDefinitionRequest,
)
from web.schemas import (  # noqa: E402
    RevalidateDefinitionResponse as RevalidateDefinitionResponse,
)
from web.schemas import (  # noqa: E402
    SourcesVerifyResponse as SourcesVerifyResponse,
)
from web.schemas import (  # noqa: E402
    SunSpecEvaluateResponse as SunSpecEvaluateResponse,
)
from web.schemas import (  # noqa: E402
    SunSpecGenerateResponse as SunSpecGenerateResponse,
)
from web.schemas import (  # noqa: E402
    SunSpecTargetItem as SunSpecTargetItem,
)
from web.schemas import (  # noqa: E402
    TagResponse as TagResponse,
)
from web.schemas import (  # noqa: E402
    ValidateResponse as ValidateResponse,
)
from web.schemas import (  # noqa: E402
    ValidationIssueItem as ValidationIssueItem,
)
from web.schemas import (  # noqa: E402
    WiringPlateItem as WiringPlateItem,
)
from web.schemas import (  # noqa: E402
    WiringPlatesCatalogResponse as WiringPlatesCatalogResponse,
)
from web.schemas import (  # noqa: E402
    WiringRangeResponse as WiringRangeResponse,
)
from web.sunspec import (  # noqa: E402
    SunSpecGenerateRequest as SunSpecGenerateRequest,
)
from web.sunspec import (  # noqa: E402
    _read_sunspec_output as _read_sunspec_output,
)
from web.sunspec import (  # noqa: E402
    router as sunspec_router,
)
from web.sunspec import (  # noqa: E402
    sunspec_evaluate as sunspec_evaluate,
)
from web.sunspec import (  # noqa: E402
    sunspec_generate as sunspec_generate,
)
from web.versions_discovery import (  # noqa: E402
    _build_discovery_response as _build_discovery_response,
)
from web.versions_discovery import (  # noqa: E402
    _confine_path as _confine_path,
)
from web.versions_discovery import (  # noqa: E402
    _parse_discovery_target as _parse_discovery_target,
)
from web.versions_discovery import (  # noqa: E402
    _validate_commit_id as _validate_commit_id,
)
from web.versions_discovery import (  # noqa: E402
    _validate_version_filename as _validate_version_filename,
)
from web.versions_discovery import (  # noqa: E402
    create_version_commit as create_version_commit,
)
from web.versions_discovery import (  # noqa: E402
    discovery_lookup as discovery_lookup,
)
from web.versions_discovery import (  # noqa: E402
    discovery_upload as discovery_upload,
)
from web.versions_discovery import (  # noqa: E402
    get_duplicates_report as get_duplicates_report,
)
from web.versions_discovery import (  # noqa: E402
    get_version_commit as get_version_commit,
)
from web.versions_discovery import (  # noqa: E402
    get_version_diff as get_version_diff,
)
from web.versions_discovery import (  # noqa: E402
    get_version_history as get_version_history,
)
from web.versions_discovery import (  # noqa: E402
    restore_version_commit as restore_version_commit,
)
from web.versions_discovery import (  # noqa: E402
    router as versions_discovery_router,
)
from web.wiring_bundle import (  # noqa: E402
    _HD_WIRING_PLATES_META as _HD_WIRING_PLATES_META,
)
from web.wiring_bundle import (  # noqa: E402
    _WIRING_IMAGE_NAME_RE as _WIRING_IMAGE_NAME_RE,
)
from web.wiring_bundle import (  # noqa: E402
    _build_companion_ini_response as _build_companion_ini_response,
)
from web.wiring_bundle import (  # noqa: E402
    _build_paired_bundle_bytes as _build_paired_bundle_bytes,
)
from web.wiring_bundle import (  # noqa: E402
    _build_wiring_range_response as _build_wiring_range_response,
)
from web.wiring_bundle import (  # noqa: E402
    _match_hd_plates as _match_hd_plates,
)
from web.wiring_bundle import (  # noqa: E402
    _range_wiring_filename as _range_wiring_filename,
)
from web.wiring_bundle import (  # noqa: E402
    _resolve_range_diagram_for_csv as _resolve_range_diagram_for_csv,
)
from web.wiring_bundle import (  # noqa: E402
    download_library_bundle as download_library_bundle,
)
from web.wiring_bundle import (  # noqa: E402
    get_wiring_image as get_wiring_image,
)
from web.wiring_bundle import (  # noqa: E402
    inspect_library_companion_ini as inspect_library_companion_ini,
)
from web.wiring_bundle import (  # noqa: E402
    inspect_library_wiring as inspect_library_wiring,
)
from web.wiring_bundle import (  # noqa: E402
    list_wiring_plates as list_wiring_plates,
)
from web.wiring_bundle import (  # noqa: E402
    router as wiring_bundle_router,
)

logger = logging.getLogger("DefFileGenerator.web")

app = FastAPI(
    title="WebdynSunPM Definition Generator API",
    description="REST API for parsing Modbus register documentation and generating validated WebdynSunPM definition files.",
    version=__version__,
)
app.router.route_class = UploadRoute
app.add_middleware(
    UploadBodyLimitMiddleware,
    max_upload_bytes_getter=lambda: MAX_UPLOAD_BYTES,
    max_edit_bytes_getter=lambda: MAX_EDIT_BYTES,
    max_multipart_overhead_bytes_getter=lambda: MAX_MULTIPART_OVERHEAD_BYTES,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)
app.add_middleware(BrowserSecurityMiddleware)
app.include_router(wiring_bundle_router)
app.include_router(sunspec_router)
app.include_router(versions_discovery_router)


@asynccontextmanager
async def _upload_workspace() -> AsyncGenerator[str, None]:
    workspace = await run_in_threadpool(tempfile.TemporaryDirectory)
    try:
        yield str(workspace.name)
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
_LIBRARY_KEY_LOCKS: weakref.WeakValueDictionary[tuple[str, ...], threading.Lock] = (
    weakref.WeakValueDictionary()
)
_LIBRARY_CATALOG_CACHE: dict[tuple[str, str], _DirectoryCatalogSnapshot] = {}
_DIR_COUNT_CACHE: dict[str, _DirectoryCountSnapshot] = {}
_KNOWLEDGE_STATS_CACHE: dict[str, tuple[int, int, dict[str, Any]]] = {}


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


_DEFAULT_ITER_DEFINITION_CSVS = iter_definition_csvs


def _scan_directory_csv_count(root: Path) -> tuple[int, tuple[tuple[str, int], ...]]:
    """Single-pass scandir walk counting non-sources CSVs and collecting directory mtimes."""
    if not root.is_dir():
        return 0, ()
    root_resolved = root.resolve()
    count = 0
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
                        if entry.is_symlink():
                            try:
                                if not Path(entry.path).resolve().is_relative_to(root_resolved):
                                    continue
                            except OSError:
                                continue
                        stack.append(Path(entry.path))
                    elif entry.name.lower().endswith(".csv"):
                        if entry.is_symlink():
                            try:
                                if not Path(entry.path).resolve().is_relative_to(root_resolved):
                                    continue
                            except OSError:
                                continue
                        if entry.is_file():
                            count += 1
        except OSError:
            continue
    mtimes.sort(key=lambda pair: pair[0])
    return count, tuple(mtimes)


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
        if iter_definition_csvs is not _DEFAULT_ITER_DEFINITION_CSVS:
            count = len(iter_definition_csvs(root_path))
            dir_mtimes = _collect_dir_mtimes(root_path)
        else:
            count, dir_mtimes = _scan_directory_csv_count(root_path)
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
        except Exception:
            logger.exception("Auto-tagging failed for %s", safe_filename)
            raise HTTPException(400, "Failed to enrich definition with canonical tags.") from None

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
            mode_enum = SunSpecCliMode(sunspec_mode)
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
            if decision.should_generate and not decision.targets:
                raise HTTPException(400, "SunSpec evaluation produced no targets.")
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
                    s_content = _read_sunspec_output(gen_res)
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
        except HTTPException:
            raise
        except Exception:
            logger.exception("SunSpec evaluation or generation failed for %s", safe_filename)
            raise HTTPException(400, "SunSpec evaluation or generation failed.") from None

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


def _supplementary_root(layout: ProjectLayout) -> Path:
    root = layout.root / "catalog"
    if root.resolve() != layout.root.resolve() / "catalog":
        raise HTTPException(status_code=409, detail="Invalid supplementary catalog root.")
    return root


def _catalog_root(layout: ProjectLayout, source: LibrarySource | None) -> Path:
    if source == "supplementary":
        return _supplementary_root(layout)
    if source == "definitions":
        return layout.definitions
    return layout.production if source or layout.production.is_dir() else layout.definitions


def _indexed_ini(path: Path) -> Path:
    from DefFileGenerator.catalog_service import resolve_companion_ini_path

    try:
        if path.resolve() != path or not (path.parent / "definitions.index.json").is_file():
            raise ValueError("Missing or redirected index")
        ini = resolve_companion_ini_path(path)
        if ini.parent != path.parent or not ini.is_file():
            raise ValueError("Invalid pair")
        return ini
    except (OSError, RuntimeError, ValueError) as exc:
        raise HTTPException(
            status_code=409, detail="Supplementary catalog integrity check failed."
        ) from exc


@app.get("/api/library", response_model=list[LibraryItem])
def get_library(
    source: LibrarySource = "production",
    category: str | None = None,
    manufacturer: str | None = None,
    q: str | None = None,
    strict_source: bool = False,
) -> list[LibraryItem]:
    """Lists definitions from the selected local catalog."""
    layout = _library_layout()
    definitions_dir = str(layout.definitions)
    production_dir = str(layout.production)

    if source == "supplementary":
        target_dir = str(_supplementary_root(layout))
        source_name: LibrarySource = source
    elif source == "production":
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
    if strict_source and source != source_name:
        return []
    all_items = _get_directory_catalog(target_dir, source_name)
    if source == "supplementary":
        for entry in all_items:
            _indexed_ini(Path(target_dir) / entry.relative_path)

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


def _relative_catalog_label(catalog_dir: str | Path, layout: ProjectLayout) -> str:
    resolved = Path(catalog_dir).resolve()
    try:
        return resolved.relative_to(layout.root.resolve()).as_posix()
    except ValueError:
        return resolved.name or "catalog"


@app.get("/api/catalog/search", response_model=CatalogSearchResponse)
async def api_catalog_search(
    q: str = "",
    manufacturer: str = "",
    prefix: str = "",
    min_registers: int = 0,
    limit: int | None = None,
    source: LibrarySource | None = None,
) -> CatalogSearchResponse:
    """Search a local catalog with companion INI and source provenance metadata."""
    from DefFileGenerator.catalog_service import search_catalog

    layout = _library_layout()
    target_dir = await run_in_threadpool(_catalog_root, layout, source)
    sources_dir = layout.root / "sources"
    try:
        result = await run_in_threadpool(
            search_catalog,
            target_dir,
            sources_dir=None if source == "supplementary" else sources_dir,
            query=q,
            manufacturer=manufacturer,
            prefix=prefix,
            min_registers=min_registers,
            limit=limit,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from None
    return CatalogSearchResponse(
        catalog_dir=_relative_catalog_label(result.catalog_dir, layout),
        total_definitions=result.total_definitions,
        matched_count=result.matched_count,
        manufacturers_count=result.manufacturers_count,
        entries=[CatalogEntryItem(**entry.to_dict()) for entry in result.entries],
    )


@app.get("/api/catalog/verify", response_model=CatalogVerifyResponse)
async def api_catalog_verify(
    strict_crlf: bool = True,
    check_ini_parity: bool = True,
    source: LibrarySource | None = None,
) -> CatalogVerifyResponse:
    """Verify the selected catalog against the 5 Pillars and Classic INI parity."""
    from DefFileGenerator.catalog_service import verify_catalog

    layout = _library_layout()
    target_dir = await run_in_threadpool(_catalog_root, layout, source)
    result = await run_in_threadpool(
        verify_catalog,
        target_dir,
        strict_crlf=strict_crlf,
        check_ini_parity=check_ini_parity,
    )
    return CatalogVerifyResponse(
        catalog_dir=_relative_catalog_label(result.catalog_dir, layout),
        total_csvs=result.total_csvs,
        valid_csvs=result.valid_csvs,
        invalid_csvs=result.invalid_csvs,
        missing_inis=result.missing_inis,
        stale_inis=result.stale_inis,
        invalid_inis=result.invalid_inis,
        passed=result.passed,
        issues=[CatalogVerifyIssueItem(**issue.to_dict()) for issue in result.issues],
    )


@app.get("/api/catalog/sources-verify", response_model=SourcesVerifyResponse)
async def api_catalog_sources_verify() -> SourcesVerifyResponse:
    """Verify sources/MANIFEST.json SHA-256 fixity and catalog linkage."""
    from DefFileGenerator.catalog_service import verify_sources_manifest

    layout = _library_layout()
    sources_dir = layout.root / "sources"
    catalog_dir = layout.production if layout.production.is_dir() else layout.definitions
    result = await run_in_threadpool(verify_sources_manifest, sources_dir, catalog_dir)
    return SourcesVerifyResponse(
        sources_dir=result.sources_dir,
        manifest_documents=result.manifest_documents,
        verified_documents=result.verified_documents,
        missing_files=list(result.missing_files),
        hash_mismatches=list(result.hash_mismatches),
        unindexed_files=list(result.unindexed_files),
        missing_definitions=list(result.missing_definitions),
        passed=result.passed,
    )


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
    if source == "supplementary":
        roots[source] = _supplementary_root(layout)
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
            if source == "supplementary":
                _indexed_ini(candidate)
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
                if source == "supplementary":
                    _indexed_ini(chosen[0])
                return chosen[0]

    raise HTTPException(status_code=404, detail=f"Definition '{safe_filename}' not found.")


def _ensure_library_path_contained(file_path: Path) -> Path:
    """Resolve *file_path* and verify it remains strictly within allowed library roots."""
    resolved = file_path.resolve()
    layout = _library_layout()
    allowed_roots = (
        layout.production.resolve(),
        layout.definitions.resolve(),
        layout.root.resolve() / "catalog",
    )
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

    size_kb = round(os.path.getsize(resolved_file_path) / 1024, 1)

    return InspectResponse(
        success=True,
        filename=resolved_file_path.name,
        category=category,
        manufacturer=mfg,
        model=model,
        size_kb=size_kb,
        register_count=len(registers),
        pillars_valid=pillars_valid,
        pillar_issues=pillar_issues,
        header={
            "protocol": protocol,
            "forced_write": header_cols[4] if len(header_cols) > 4 else "",
            "category": category,
            "manufacturer": mfg,
            "model": model,
        },
        registers=registers,
        csv_content=csv_content,
    )


def _wiring_images_root() -> Path:
    return (_library_layout().root / "docs" / "images").resolve()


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
    writer.writerow(
        [
            protocol,
            category,
            manufacturer,
            model,
            _sanitize_revalidate_field(payload.forced_write),
            "",
            "",
            "",
            "",
            "",
            "",
        ]
    )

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
            except Exception:
                logger.exception("Auto-tagging during revalidation failed")
                raise HTTPException(
                    400, "Failed to enrich definition with canonical tags."
                ) from None

        from DefFileGenerator.production_governor import verify_file_pillars

        pillars_valid, pillar_issues = verify_file_pillars(Path(temp_file_real), strict_crlf=True)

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

        def _verify() -> dict[str, Any]:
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

    events: deque[dict[str, Any]] = deque(maxlen=safe_limit)
    try:
        with open(log_path, encoding="utf-8") as f:
            for line in f:
                if line.strip():
                    events.append(json.loads(line))
        return list(reversed(events))
    except Exception as e:
        logger.warning("Could not read audit log: %s", e)
        return []


@app.get("/api/knowledge-stats")
def get_knowledge_stats() -> dict[str, Any]:
    """Returns statistics from the semantic dataset knowledge base (cached by mtime/size)."""
    kb_path = os.path.abspath(
        os.path.join(os.path.dirname(__file__), "..", "DefFileGenerator", "dataset_knowledge.json")
    )
    if not os.path.exists(kb_path):
        return {"total_mappings": 0, "unique_tags": 0}

    try:
        resolved_kb = os.path.realpath(kb_path)
        st = os.stat(resolved_kb)
        with _LIBRARY_CACHE_LOCK:
            cached = _KNOWLEDGE_STATS_CACHE.get(resolved_kb)
            if cached is not None and cached[0] == st.st_mtime_ns and cached[1] == st.st_size:
                return dict(cached[2])

        with open(resolved_kb, encoding="utf-8") as f:
            data = json.load(f)
        mappings = data.get("name_to_tag", {})
        unique_tags = set(mappings.values())
        payload = {
            "total_mappings": len(mappings),
            "unique_tags": len(unique_tags),
            "schema_version": data.get("schema_version", "1.0.0"),
            "last_updated": data.get("last_updated", ""),
        }
        with _LIBRARY_CACHE_LOCK:
            _KNOWLEDGE_STATS_CACHE[resolved_kb] = (st.st_mtime_ns, st.st_size, payload)
        return dict(payload)
    except Exception as e:
        logger.warning("Could not read knowledge stats: %s", e)
        return {"total_mappings": 0, "unique_tags": 0}


_WORKSPACE_ROOT = Path(__file__).resolve().parent.parent


def _get_version_control() -> _version_manager.DefinitionVersionControl:
    return _version_manager.DefinitionVersionControl(repo_root=_WORKSPACE_ROOT)


# Serve static web frontend assets
static_dir = os.path.join(os.path.dirname(__file__), "static")
if os.path.exists(static_dir):
    app.mount("/static", StaticFiles(directory=static_dir), name="static")


@app.get("/", response_model=None)
def read_root() -> FileResponse | dict[str, str]:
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
