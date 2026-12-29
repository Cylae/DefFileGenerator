#!/usr/bin/env python3
"""
FastAPI Web Backend for WebdynSunPM DefFileGenerator.

Assembles modular APIRouters from ``web.routers`` while preserving every historical
symbol and monkeypatchable hook on ``web.app`` for backward compatibility.
"""

import logging
import os
import sys
import threading
from typing import Any

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles

from DefFileGenerator._version import __version__
from DefFileGenerator.def_gen import Generator, run_generator
from DefFileGenerator.extractor import Extractor
from DefFileGenerator.io_utils import iter_definition_csvs
from web.middleware import (
    MAX_EDIT_BYTES as MAX_EDIT_BYTES,
)
from web.middleware import (
    MAX_MULTIPART_OVERHEAD_BYTES as MAX_MULTIPART_OVERHEAD_BYTES,
)
from web.middleware import (
    MAX_UPLOAD_BYTES as MAX_UPLOAD_BYTES,
)
from web.middleware import (
    MAX_WEB_REGISTERS as MAX_WEB_REGISTERS,
)
from web.middleware import (
    UPLOAD_CHUNK_BYTES as UPLOAD_CHUNK_BYTES,
)
from web.middleware import (
    UPLOAD_PATHS as UPLOAD_PATHS,
)
from web.middleware import (
    BrowserSecurityMiddleware as BrowserSecurityMiddleware,
)
from web.middleware import (
    UploadBodyLimitMiddleware as UploadBodyLimitMiddleware,
)
from web.middleware import (
    UploadRoute as UploadRoute,
)
from web.middleware import (
    _classify_pillar_issues as _classify_pillar_issues,
)
from web.middleware import (
    _sanitize_upload_filename as _sanitize_upload_filename,
)
from web.routers import (
    catalog_router,
    convert_router,
    inspector_router,
    lab_router,
    system_router,
    validation_router,
)
from web.routers.catalog import (
    api_catalog_diff as api_catalog_diff,
)
from web.routers.catalog import (
    api_catalog_quality as api_catalog_quality,
)
from web.routers.catalog import (
    api_catalog_search as api_catalog_search,
)
from web.routers.catalog import (
    api_catalog_sources_verify as api_catalog_sources_verify,
)
from web.routers.catalog import (
    api_catalog_verify as api_catalog_verify,
)
from web.routers.catalog import (
    get_library as get_library,
)
from web.routers.convert import (
    convert_batch as convert_batch,
)
from web.routers.convert import (
    convert_file as convert_file,
)
from web.routers.inspector import (
    download_library_file as download_library_file,
)
from web.routers.inspector import (
    inspect_library_file as inspect_library_file,
)
from web.routers.inspector import (
    revalidate_definition as revalidate_definition,
)
from web.routers.lab import (
    get_lab_fault_modes as get_lab_fault_modes,
)
from web.routers.lab import (
    simulate_virtual_lab as simulate_virtual_lab,
)
from web.routers.system import (
    get_audit_trail as get_audit_trail,
)
from web.routers.system import (
    get_knowledge_stats as get_knowledge_stats,
)
from web.routers.system import (
    health_check as health_check,
)
from web.routers.system import (
    read_root as read_root,
)
from web.routers.validation import (
    audit_file as audit_file,
)
from web.routers.validation import (
    check_pillars as check_pillars,
)
from web.routers.validation import (
    tag_file as tag_file,
)
from web.routers.validation import (
    validate_file as validate_file,
)
from web.schemas import (
    AuditResponse as AuditResponse,
)
from web.schemas import (
    BatchConvertItemResponse as BatchConvertItemResponse,
)
from web.schemas import (
    BatchConvertResponse as BatchConvertResponse,
)
from web.schemas import (
    CatalogEntryItem as CatalogEntryItem,
)
from web.schemas import (
    CatalogQualityEntry as CatalogQualityEntry,
)
from web.schemas import (
    CatalogQualityResponse as CatalogQualityResponse,
)
from web.schemas import (
    CatalogSearchResponse as CatalogSearchResponse,
)
from web.schemas import (
    CatalogVerifyIssueItem as CatalogVerifyIssueItem,
)
from web.schemas import (
    CatalogVerifyResponse as CatalogVerifyResponse,
)
from web.schemas import (
    CommitRequest as CommitRequest,
)
from web.schemas import (
    CompanionIniResponse as CompanionIniResponse,
)
from web.schemas import (
    ConvertResponse as ConvertResponse,
)
from web.schemas import (
    DefinitionDiffRequest as DefinitionDiffRequest,
)
from web.schemas import (
    DefinitionDiffResponse as DefinitionDiffResponse,
)
from web.schemas import (
    DiscoveryLookupRequest as DiscoveryLookupRequest,
)
from web.schemas import (
    DiscoveryResponse as DiscoveryResponse,
)
from web.schemas import (
    HealthResponse as HealthResponse,
)
from web.schemas import (
    InspectResponse as InspectResponse,
)
from web.schemas import (
    LabFaultSpec as LabFaultSpec,
)
from web.schemas import (
    LabSimulateRequest as LabSimulateRequest,
)
from web.schemas import (
    LabSimulateResponse as LabSimulateResponse,
)
from web.schemas import (
    LibraryItem as LibraryItem,
)
from web.schemas import (
    LibrarySource as LibrarySource,
)
from web.schemas import (
    PillarsResponse as PillarsResponse,
)
from web.schemas import (
    RegisterEditItem as RegisterEditItem,
)
from web.schemas import (
    RestoreRequest as RestoreRequest,
)
from web.schemas import (
    RevalidateDefinitionRequest as RevalidateDefinitionRequest,
)
from web.schemas import (
    RevalidateDefinitionResponse as RevalidateDefinitionResponse,
)
from web.schemas import (
    SourcesVerifyResponse as SourcesVerifyResponse,
)
from web.schemas import (
    SunSpecEvaluateResponse as SunSpecEvaluateResponse,
)
from web.schemas import (
    SunSpecGenerateResponse as SunSpecGenerateResponse,
)
from web.schemas import (
    SunSpecTargetItem as SunSpecTargetItem,
)
from web.schemas import (
    TagResponse as TagResponse,
)
from web.schemas import (
    ValidateResponse as ValidateResponse,
)
from web.schemas import (
    ValidationIssueItem as ValidationIssueItem,
)
from web.schemas import (
    WiringPlateItem as WiringPlateItem,
)
from web.schemas import (
    WiringPlatesCatalogResponse as WiringPlatesCatalogResponse,
)
from web.schemas import (
    WiringRangeResponse as WiringRangeResponse,
)
from web.services import documents as _documents
from web.services import library_cache as _library_cache
from web.services.documents import (
    _audit_document as _audit_document,
)
from web.services.documents import (
    _edit_coefficient as _edit_coefficient,
)
from web.services.documents import (
    _sanitize_revalidate_field as _sanitize_revalidate_field,
)
from web.services.documents import (
    _serialize_issues as _serialize_issues,
)
from web.services.documents import (
    _tag_document as _tag_document,
)
from web.services.library_cache import (
    _KNOWLEDGE_STATS_CACHE as _KNOWLEDGE_STATS_CACHE,
)
from web.services.library_cache import (
    _LIBRARY_CACHE_LOCK as _LIBRARY_CACHE_LOCK,
)
from web.services.library_cache import (
    _LIBRARY_CATEGORY_MAP as _LIBRARY_CATEGORY_MAP,
)
from web.services.library_cache import (
    _WORKSPACE_ROOT as _WORKSPACE_ROOT,
)
from web.services.library_cache import (
    _CachedCatalogFile as _CachedCatalogFile,
)
from web.services.library_cache import (
    _catalog_root as _catalog_root,
)
from web.services.library_cache import (
    _collect_dir_mtimes as _collect_dir_mtimes,
)
from web.services.library_cache import (
    _count_csv_registers as _count_csv_registers,
)
from web.services.library_cache import (
    _DirectoryCatalogSnapshot as _DirectoryCatalogSnapshot,
)
from web.services.library_cache import (
    _DirectoryCountSnapshot as _DirectoryCountSnapshot,
)
from web.services.library_cache import (
    _ensure_library_path_contained as _ensure_library_path_contained,
)
from web.services.library_cache import (
    _get_version_control as _get_version_control,
)
from web.services.library_cache import (
    _indexed_ini as _indexed_ini,
)
from web.services.library_cache import (
    _is_library_definition as _is_library_definition,
)
from web.services.library_cache import (
    _library_layout as _library_layout,
)
from web.services.library_cache import (
    _relative_catalog_label as _relative_catalog_label,
)
from web.services.library_cache import (
    _resolve_library_definition as _resolve_library_definition,
)
from web.services.library_cache import (
    _save_upload as _save_upload,
)
from web.services.library_cache import (
    _supplementary_root as _supplementary_root,
)
from web.services.library_cache import (
    _upload_workspace as _upload_workspace,
)
from web.services.library_cache import (
    _wiring_images_root as _wiring_images_root,
)
from web.services.library_cache import (
    clear_library_cache as clear_library_cache,
)
from web.services.library_cache import (
    get_library_cache_stats as get_library_cache_stats,
)
from web.sunspec import (
    SunSpecGenerateRequest as SunSpecGenerateRequest,
)
from web.sunspec import (
    _read_sunspec_output as _read_sunspec_output,
)
from web.sunspec import (
    router as sunspec_router,
)
from web.sunspec import (
    sunspec_evaluate as sunspec_evaluate,
)
from web.sunspec import (
    sunspec_generate as sunspec_generate,
)
from web.versions_discovery import (
    _build_discovery_response as _build_discovery_response,
)
from web.versions_discovery import (
    _confine_path as _confine_path,
)
from web.versions_discovery import (
    _parse_discovery_target as _parse_discovery_target,
)
from web.versions_discovery import (
    _validate_commit_id as _validate_commit_id,
)
from web.versions_discovery import (
    _validate_version_filename as _validate_version_filename,
)
from web.versions_discovery import (
    create_version_commit as create_version_commit,
)
from web.versions_discovery import (
    discovery_lookup as discovery_lookup,
)
from web.versions_discovery import (
    discovery_upload as discovery_upload,
)
from web.versions_discovery import (
    get_duplicates_report as get_duplicates_report,
)
from web.versions_discovery import (
    get_version_commit as get_version_commit,
)
from web.versions_discovery import (
    get_version_diff as get_version_diff,
)
from web.versions_discovery import (
    get_version_history as get_version_history,
)
from web.versions_discovery import (
    restore_version_commit as restore_version_commit,
)
from web.versions_discovery import (
    router as versions_discovery_router,
)
from web.wiring_bundle import (
    _HD_WIRING_PLATES_META as _HD_WIRING_PLATES_META,
)
from web.wiring_bundle import (
    _WIRING_IMAGE_NAME_RE as _WIRING_IMAGE_NAME_RE,
)
from web.wiring_bundle import (
    _build_companion_ini_response as _build_companion_ini_response,
)
from web.wiring_bundle import (
    _build_paired_bundle_bytes as _build_paired_bundle_bytes,
)
from web.wiring_bundle import (
    _build_wiring_range_response as _build_wiring_range_response,
)
from web.wiring_bundle import (
    _match_hd_plates as _match_hd_plates,
)
from web.wiring_bundle import (
    _range_wiring_filename as _range_wiring_filename,
)
from web.wiring_bundle import (
    _resolve_range_diagram_for_csv as _resolve_range_diagram_for_csv,
)
from web.wiring_bundle import (
    download_library_bundle as download_library_bundle,
)
from web.wiring_bundle import (
    get_wiring_image as get_wiring_image,
)
from web.wiring_bundle import (
    inspect_library_companion_ini as inspect_library_companion_ini,
)
from web.wiring_bundle import (
    inspect_library_wiring as inspect_library_wiring,
)
from web.wiring_bundle import (
    list_wiring_plates as list_wiring_plates,
)
from web.wiring_bundle import (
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

_raw_cors_origins = os.environ.get("DEFFILEGEN_CORS_ORIGINS", "").strip()
_cors_origins = (
    [o.strip() for o in _raw_cors_origins.split(",") if o.strip()] if _raw_cors_origins else []
)
app.add_middleware(
    CORSMiddleware,
    allow_origins=_cors_origins,
    allow_origin_regex=r"^https?://(127\.0\.0\.1|localhost)(:\d+)?$" if not _cors_origins else None,
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)
app.add_middleware(BrowserSecurityMiddleware)

app.include_router(wiring_bundle_router)
app.include_router(sunspec_router)
app.include_router(versions_discovery_router)
app.include_router(convert_router)
app.include_router(validation_router)
app.include_router(catalog_router)
app.include_router(inspector_router)
app.include_router(lab_router)
app.include_router(system_router)


def _get_directory_csv_count(dir_path: str) -> int:
    return _library_cache._get_directory_csv_count(dir_path, iter_csvs_fn=iter_definition_csvs)


def _get_directory_catalog(dir_path: str, source_label: str) -> list[LibraryItem]:
    return _library_cache._get_directory_catalog(
        dir_path, source_label, count_regs_fn=_count_csv_registers
    )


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
    address_convention: str = "none",
    byte_order: str | None = None,
    sort_registers: bool = False,
    deduplicate_policy: str = "warn",
    canonicalize_units: bool = False,
    extract_units_from_name: bool = False,
    emit_classic_ini: bool = False,
    verify_loopback: bool = False,
    enable_ocr: bool = False,
    export_targets: tuple[str, ...] | list[str] = (),
) -> dict[str, Any]:
    return _documents._convert_document(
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
        address_convention=address_convention,
        byte_order=byte_order,
        sort_registers=sort_registers,
        deduplicate_policy=deduplicate_policy,
        canonicalize_units=canonicalize_units,
        extract_units_from_name=extract_units_from_name,
        emit_classic_ini=emit_classic_ini,
        verify_loopback=verify_loopback,
        enable_ocr=enable_ocr,
        export_targets=export_targets,
        extractor_cls=Extractor,
        generator_cls=Generator,
        run_generator_fn=run_generator,
    )


def _validate_document(input_path: str, safe_filename: str) -> dict[str, Any]:
    return _documents._validate_document(input_path, safe_filename, generator_cls=Generator)


static_dir = os.path.join(os.path.dirname(__file__), "static")
if os.path.exists(static_dir):
    app.mount("/static", StaticFiles(directory=static_dir), name="static")


def run_server(host: str = "127.0.0.1", port: int = 8000, open_browser: bool = False) -> None:
    """
    Launch the WebdynSunPM Studio web application with uvicorn.

    Args:
        host: Host address to bind the server to (default: 127.0.0.1).
        port: Port number to listen on (default: 8000).
        open_browser: Whether to automatically launch the default browser.
    """
    import webbrowser

    import uvicorn

    if host.strip().lower() not in {"127.0.0.1", "::1", "localhost"}:
        logging.getLogger("DefFileGenerator.web").warning(
            "Binding Web Studio to non-loopback host %r without built-in authentication; "
            "place behind an authenticated reverse proxy.",
            host,
        )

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
