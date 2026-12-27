"""Catalog listing, search, verification, quality observatory, and diff routes."""

from __future__ import annotations

import os
from pathlib import Path

from fastapi import APIRouter, HTTPException
from fastapi.concurrency import run_in_threadpool

from web.middleware import UploadRoute
from web.schemas import (
    CatalogEntryItem,
    CatalogQualityResponse,
    CatalogSearchResponse,
    CatalogVerifyIssueItem,
    CatalogVerifyResponse,
    DefinitionDiffRequest,
    DefinitionDiffResponse,
    LibraryItem,
    LibrarySource,
    SourcesVerifyResponse,
)
from web.services import lab as _lab_service
from web.services import library_cache as _library_cache
from web.services.hooks import app_override

router = APIRouter(route_class=UploadRoute)


@router.get("/api/library", response_model=list[LibraryItem])
def get_library(
    source: LibrarySource = "production",
    category: str | None = None,
    manufacturer: str | None = None,
    q: str | None = None,
    strict_source: bool = False,
) -> list[LibraryItem]:
    """Lists definitions from the selected local catalog."""
    layout = app_override("_library_layout", _library_cache._library_layout)()
    definitions_dir = str(layout.definitions)
    production_dir = str(layout.production)

    if source == "supplementary":
        target_dir = str(
            app_override("_supplementary_root", _library_cache._supplementary_root)(layout)
        )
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

    get_catalog_fn = app_override("_get_directory_catalog", _library_cache._get_directory_catalog)
    all_items = get_catalog_fn(target_dir, source_name)
    if source == "supplementary":
        indexed_ini_fn = app_override("_indexed_ini", _library_cache._indexed_ini)
        for entry in all_items:
            indexed_ini_fn(Path(target_dir) / entry.relative_path)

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


@router.get("/api/catalog/search", response_model=CatalogSearchResponse)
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

    layout = app_override("_library_layout", _library_cache._library_layout)()
    catalog_root_fn = app_override("_catalog_root", _library_cache._catalog_root)
    rel_label_fn = app_override("_relative_catalog_label", _library_cache._relative_catalog_label)
    target_dir = await run_in_threadpool(catalog_root_fn, layout, source)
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
        catalog_dir=rel_label_fn(result.catalog_dir, layout),
        total_definitions=result.total_definitions,
        matched_count=result.matched_count,
        manufacturers_count=result.manufacturers_count,
        entries=[CatalogEntryItem(**entry.to_dict()) for entry in result.entries],
    )


@router.get("/api/catalog/verify", response_model=CatalogVerifyResponse)
async def api_catalog_verify(
    strict_crlf: bool = True,
    check_ini_parity: bool = True,
    source: LibrarySource | None = None,
) -> CatalogVerifyResponse:
    """Verify the selected catalog against the 5 Pillars and Classic INI parity."""
    from DefFileGenerator.catalog_service import verify_catalog

    layout = app_override("_library_layout", _library_cache._library_layout)()
    catalog_root_fn = app_override("_catalog_root", _library_cache._catalog_root)
    rel_label_fn = app_override("_relative_catalog_label", _library_cache._relative_catalog_label)
    target_dir = await run_in_threadpool(catalog_root_fn, layout, source)
    result = await run_in_threadpool(
        verify_catalog,
        target_dir,
        strict_crlf=strict_crlf,
        check_ini_parity=check_ini_parity,
    )
    return CatalogVerifyResponse(
        catalog_dir=rel_label_fn(result.catalog_dir, layout),
        total_csvs=result.total_csvs,
        valid_csvs=result.valid_csvs,
        invalid_csvs=result.invalid_csvs,
        missing_inis=result.missing_inis,
        stale_inis=result.stale_inis,
        invalid_inis=result.invalid_inis,
        passed=result.passed,
        issues=[CatalogVerifyIssueItem(**issue.to_dict()) for issue in result.issues],
    )


@router.get("/api/catalog/sources-verify", response_model=SourcesVerifyResponse)
async def api_catalog_sources_verify() -> SourcesVerifyResponse:
    """Verify sources/MANIFEST.json SHA-256 fixity and catalog linkage."""
    from DefFileGenerator.catalog_service import verify_sources_manifest

    layout = app_override("_library_layout", _library_cache._library_layout)()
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


@router.get("/api/catalog/quality", response_model=CatalogQualityResponse)
async def api_catalog_quality(
    source: LibrarySource | None = None,
    limit: int | None = None,
) -> CatalogQualityResponse:
    """Compute QualityScorecard metrics across the selected catalog directory."""
    if limit is not None and limit < 1:
        raise HTTPException(status_code=400, detail="limit must be >= 1.")
    layout = app_override("_library_layout", _library_cache._library_layout)()
    catalog_root_fn = app_override("_catalog_root", _library_cache._catalog_root)
    rel_label_fn = app_override("_relative_catalog_label", _library_cache._relative_catalog_label)
    target_dir = await run_in_threadpool(catalog_root_fn, layout, source)
    source_name = source or ("production" if layout.production.is_dir() else "definitions")
    payload = await run_in_threadpool(
        _lab_service.compute_catalog_quality,
        target_dir,
        catalog_label=rel_label_fn(target_dir, layout),
        source_name=source_name,
        limit=limit,
    )
    return CatalogQualityResponse(**payload)


@router.post("/api/catalog/diff", response_model=DefinitionDiffResponse)
async def api_catalog_diff(payload: DefinitionDiffRequest) -> DefinitionDiffResponse:
    """Compare two confined catalog files or inline CSV payloads side by side."""
    result = await run_in_threadpool(
        _lab_service.compute_definition_diff,
        left_source=payload.left_source,
        left_filename=payload.left_filename,
        left_relative_path=payload.left_relative_path,
        left_csv=payload.left_csv,
        right_source=payload.right_source,
        right_filename=payload.right_filename,
        right_relative_path=payload.right_relative_path,
        right_csv=payload.right_csv,
    )
    return DefinitionDiffResponse(**result)


__all__ = [
    "api_catalog_diff",
    "api_catalog_quality",
    "api_catalog_search",
    "api_catalog_sources_verify",
    "api_catalog_verify",
    "get_library",
    "router",
]
