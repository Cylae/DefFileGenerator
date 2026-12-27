"""Validation, canonical SunPM tagging, audit, and Apollo 5-Pillar routes."""

from __future__ import annotations

import os

import anyio
from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool

from web.middleware import UploadRoute, _classify_pillar_issues, _sanitize_upload_filename
from web.schemas import AuditResponse, PillarsResponse, TagResponse, ValidateResponse
from web.services import documents as _documents
from web.services import library_cache as _library_cache
from web.services.hooks import app_override

router = APIRouter(route_class=UploadRoute)


@router.post("/api/validate", response_model=ValidateResponse)
async def validate_file(file: UploadFile = File(...)) -> ValidateResponse:
    """Validates an uploaded WebdynSunPM CSV definition file."""
    safe_filename = _sanitize_upload_filename(file.filename, allow_basename=True)

    ext = os.path.splitext(safe_filename)[1].lower()
    if ext not in {".csv", ".txt"}:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file format '{ext}'. Validation requires a CSV definition file (.csv, .txt).",
        )

    workspace_ctx = app_override("_upload_workspace", _library_cache._upload_workspace)
    save_fn = app_override("_save_upload", _library_cache._save_upload)
    validate_fn = app_override("_validate_document", _documents._validate_document)

    async with workspace_ctx() as temp_dir:
        input_path = os.path.join(temp_dir, f"source_input{ext}")
        await save_fn(file, input_path)

        result = await run_in_threadpool(validate_fn, input_path, safe_filename)
        return ValidateResponse(**result)


@router.post("/api/tag", response_model=TagResponse)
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

    workspace_ctx = app_override("_upload_workspace", _library_cache._upload_workspace)
    save_fn = app_override("_save_upload", _library_cache._save_upload)
    tag_fn = app_override("_tag_document", _documents._tag_document)

    async with workspace_ctx() as temp_dir:
        in_dir = os.path.join(temp_dir, "in")
        out_dir = os.path.join(temp_dir, "out")
        await anyio.Path(in_dir).mkdir()
        await anyio.Path(out_dir).mkdir()
        input_path = os.path.join(in_dir, safe_filename)
        output_path = os.path.join(out_dir, safe_filename)
        await save_fn(file, input_path)

        result = await run_in_threadpool(
            tag_fn,
            input_path,
            output_path,
            safe_filename,
            category,
            overwrite,
            normalize_legacy,
        )
        return TagResponse(**result)


@router.post("/api/audit", response_model=AuditResponse)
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

    workspace_ctx = app_override("_upload_workspace", _library_cache._upload_workspace)
    save_fn = app_override("_save_upload", _library_cache._save_upload)
    audit_fn = app_override("_audit_document", _documents._audit_document)

    async with workspace_ctx() as temp_dir:
        in_dir = os.path.join(temp_dir, "in")
        out_dir = os.path.join(temp_dir, "out")
        await anyio.Path(in_dir).mkdir()
        await anyio.Path(out_dir).mkdir()
        input_path = os.path.join(in_dir, safe_filename)
        output_path = os.path.join(out_dir, safe_filename)
        await save_fn(file, input_path)

        result = await run_in_threadpool(
            audit_fn,
            input_path,
            output_path,
            safe_filename,
            strict_overlap,
            auto_fix,
        )
        return AuditResponse(**result)


@router.post("/api/pillars", response_model=PillarsResponse)
async def check_pillars(file: UploadFile = File(...)) -> PillarsResponse:
    """Evaluates an uploaded CSV definition file against the 5 Apollo Production Pillars."""
    safe_filename = _sanitize_upload_filename(file.filename)
    ext = os.path.splitext(safe_filename)[1].lower()
    if ext not in {".csv", ".txt"}:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file format '{ext}'. 5-Pillar check requires a CSV definition file (.csv, .txt).",
        )

    workspace_ctx = app_override("_upload_workspace", _library_cache._upload_workspace)
    save_fn = app_override("_save_upload", _library_cache._save_upload)

    async with workspace_ctx() as temp_dir:
        input_path = os.path.join(temp_dir, safe_filename)
        await save_fn(file, input_path)

        def _verify() -> PillarsResponse:
            from pathlib import Path

            from DefFileGenerator.production_governor import verify_file_pillars

            is_valid, issues = verify_file_pillars(Path(input_path))
            classify_fn = app_override("_classify_pillar_issues", _classify_pillar_issues)
            pillars_status = classify_fn(issues)
            with open(input_path, encoding="utf-8", errors="ignore") as fp:
                reg_count = max(0, sum(1 for line in fp if line.strip()) - 1)

            return PillarsResponse(
                success=True,
                filename=safe_filename,
                is_valid=is_valid,
                issues=issues,
                pillars=pillars_status,
                register_count=reg_count,
                stats={
                    "total_issues": len(issues),
                    "passed_pillars": sum(1 for v in pillars_status.values() if v),
                    "total_pillars": len(pillars_status),
                },
            )

        return await run_in_threadpool(_verify)


__all__ = ["audit_file", "check_pillars", "router", "tag_file", "validate_file"]
