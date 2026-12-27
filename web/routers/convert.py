"""Document conversion & batch multi-file compiler routes."""

from __future__ import annotations

import contextlib
import os
from collections.abc import Callable
from pathlib import Path
from typing import Any

import anyio
from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool

from DefFileGenerator.core.backends.base import BackendRegistry
from DefFileGenerator.core.protocol_intel import (
    VALID_ADDRESS_CONVENTIONS,
    VALID_BYTE_ORDERS,
    VALID_DEDUPLICATE_POLICIES,
)
from DefFileGenerator.extractor import SUPPORTED_EXTRACT_EXTENSIONS
from web.middleware import (
    MAX_UPLOAD_BYTES,
    UPLOAD_CHUNK_BYTES,
    UploadRoute,
    _sanitize_upload_filename,
)
from web.schemas import BatchConvertItemResponse, BatchConvertResponse, ConvertResponse
from web.services import documents as _documents
from web.services import library_cache as _library_cache
from web.services.hooks import app_override

router = APIRouter(route_class=UploadRoute)

MAX_BATCH_FILES = 20


def _validate_convert_options(
    *,
    sunspec_mode: str,
    address_convention: str,
    byte_order: str,
    deduplicate_policy: str,
    export_targets: str = "",
) -> tuple[str | None, tuple[str, ...]]:
    if sunspec_mode not in {"auto", "force", "off"}:
        raise HTTPException(400, "Invalid SunSpec mode")
    if address_convention not in VALID_ADDRESS_CONVENTIONS:
        raise HTTPException(400, f"Invalid address_convention: {address_convention!r}")
    norm_byte_order: str | None = byte_order.strip().upper() or None
    if norm_byte_order is not None and norm_byte_order not in VALID_BYTE_ORDERS:
        raise HTTPException(400, f"Invalid byte_order: {byte_order!r}")
    if deduplicate_policy not in VALID_DEDUPLICATE_POLICIES:
        raise HTTPException(400, f"Invalid deduplicate_policy: {deduplicate_policy!r}")

    resolved_targets: list[str] = []
    if export_targets.strip():
        registry = BackendRegistry.default()
        for raw_target in export_targets.split(","):
            tok = raw_target.strip()
            if not tok:
                continue
            try:
                canonical = registry.resolve_name(tok)
            except ValueError as exc:
                raise HTTPException(400, str(exc)) from None
            if canonical not in resolved_targets:
                resolved_targets.append(canonical)
    return norm_byte_order, tuple(resolved_targets)


@router.post("/api/convert", response_model=ConvertResponse)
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
    address_convention: str = Form("none"),
    byte_order: str = Form(""),
    sort_registers: bool = Form(False),
    deduplicate_policy: str = Form("warn"),
    canonicalize_units: bool = Form(False),
    extract_units_from_name: bool = Form(False),
    emit_classic_ini: bool = Form(False),
    verify_loopback: bool = Form(False),
    enable_ocr: bool = Form(False),
    export_targets: str = Form(""),
) -> ConvertResponse:
    """Convert PDF, Excel, delimited text, Markdown, HTML, DOCX, YAML, XML or JSON to WebdynSunPM CSV."""
    norm_byte_order, parsed_targets = _validate_convert_options(
        sunspec_mode=sunspec_mode,
        address_convention=address_convention,
        byte_order=byte_order,
        deduplicate_policy=deduplicate_policy,
        export_targets=export_targets,
    )
    safe_filename = _sanitize_upload_filename(file.filename, allow_basename=True)

    ext = os.path.splitext(safe_filename)[1].lower()
    if ext not in SUPPORTED_EXTRACT_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file format '{ext}'. Allowed formats include PDF, Excel, CSV, TSV, TXT, XML, JSON, Markdown, HTML, DOCX and YAML.",
        )

    workspace_ctx = app_override("_upload_workspace", _library_cache._upload_workspace)
    save_fn = app_override("_save_upload", _library_cache._save_upload)
    convert_fn: Callable[..., dict[str, Any]] = app_override(
        "_convert_document", _documents._convert_document
    )

    async with workspace_ctx() as temp_dir:
        input_path = os.path.join(temp_dir, f"source_input{ext}")
        output_path = os.path.join(temp_dir, "generated_definition.csv")

        await save_fn(file, input_path)
        extra_kwargs: dict[str, Any] = {}
        if enable_ocr:
            extra_kwargs["enable_ocr"] = True
        if parsed_targets:
            extra_kwargs["export_targets"] = parsed_targets
        result = await run_in_threadpool(
            convert_fn,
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
            address_convention,
            norm_byte_order,
            sort_registers,
            deduplicate_policy,
            canonicalize_units,
            extract_units_from_name,
            emit_classic_ini,
            verify_loopback,
            **extra_kwargs,
        )
        return ConvertResponse(**result)


@router.post("/api/convert/batch", response_model=BatchConvertResponse)
async def convert_batch(
    files: list[UploadFile] = File(...),
    manufacturer: str = Form("Manufacturer"),
    model: str = Form("Model"),
    protocol: str = Form("Modbus"),
    category: str = Form("Inverter"),
    address_offset: int = Form(0, ge=-65535, le=65535),
    forced_write: str = Form(""),
    tag: bool = Form(True),
    sunspec_mode: str = Form("off"),
    sunspec_base: int = Form(40000, ge=0, le=65535),
    sunspec_ports: int = Form(0, ge=0, le=64),
    address_convention: str = Form("none"),
    byte_order: str = Form(""),
    sort_registers: bool = Form(False),
    deduplicate_policy: str = Form("warn"),
    canonicalize_units: bool = Form(False),
    extract_units_from_name: bool = Form(False),
    emit_classic_ini: bool = Form(False),
    verify_loopback: bool = Form(False),
    enable_ocr: bool = Form(False),
) -> BatchConvertResponse:
    """Batch-compile multiple uploaded register maps with bounded file count and total size."""
    closed_indices: set[int] = set()
    try:
        if not files:
            raise HTTPException(status_code=400, detail="At least one file is required.")
        if len(files) > MAX_BATCH_FILES:
            raise HTTPException(
                status_code=413,
                detail=f"Batch upload exceeds maximum of {MAX_BATCH_FILES} files.",
            )

        norm_byte_order, _ = _validate_convert_options(
            sunspec_mode=sunspec_mode,
            address_convention=address_convention,
            byte_order=byte_order,
            deduplicate_policy=deduplicate_policy,
        )

        max_total_bytes = int(app_override("MAX_UPLOAD_BYTES", MAX_UPLOAD_BYTES))
        chunk_bytes = int(app_override("UPLOAD_CHUNK_BYTES", UPLOAD_CHUNK_BYTES))
        workspace_ctx = app_override("_upload_workspace", _library_cache._upload_workspace)
        convert_fn: Callable[..., dict[str, Any]] = app_override(
            "_convert_document", _documents._convert_document
        )

        results_by_idx: dict[int, BatchConvertItemResponse] = {}
        cumulative_bytes = 0

        async with workspace_ctx() as temp_dir:
            staged_items: list[tuple[int, str, str, str, str]] = []
            for idx, upload in enumerate(files):
                try:
                    safe_name = _sanitize_upload_filename(upload.filename, allow_basename=True)
                except HTTPException as exc:
                    closed_indices.add(idx)
                    with anyio.CancelScope(shield=True), contextlib.suppress(Exception):
                        await upload.close()
                    results_by_idx[idx] = BatchConvertItemResponse(
                        filename=str(upload.filename or f"file_{idx + 1}"),
                        success=False,
                        error=str(exc.detail),
                    )
                    continue

                ext = os.path.splitext(safe_name)[1].lower()
                input_path = os.path.join(temp_dir, f"batch_{idx}{ext or '.bin'}")
                try:
                    async with await anyio.open_file(input_path, "wb") as handle:
                        while True:
                            chunk = await upload.read(chunk_bytes)
                            if not chunk:
                                break
                            cumulative_bytes += len(chunk)
                            if cumulative_bytes > max_total_bytes:
                                raise HTTPException(
                                    status_code=413,
                                    detail=f"Batch upload exceeds the {max_total_bytes // (1024 * 1024)} MiB total limit.",
                                )
                            await handle.write(chunk)
                finally:
                    closed_indices.add(idx)
                    with anyio.CancelScope(shield=True), contextlib.suppress(Exception):
                        await upload.close()

                if ext not in SUPPORTED_EXTRACT_EXTENSIONS:
                    results_by_idx[idx] = BatchConvertItemResponse(
                        filename=safe_name,
                        success=False,
                        error=f"Unsupported file format '{ext}'.",
                    )
                    continue

                item_dir = os.path.join(temp_dir, f"out_{idx}")
                await anyio.Path(item_dir).mkdir(parents=True, exist_ok=True)
                output_path = os.path.join(item_dir, "generated_definition.csv")
                staged_items.append((idx, safe_name, ext, input_path, output_path))

            for idx, safe_name, ext, input_path, output_path in staged_items:
                per_model = (
                    Path(safe_name).stem
                    if len(files) > 1 and model.strip() in ("", "Model")
                    else model
                )
                try:
                    extra_kwargs: dict[str, Any] = {}
                    if enable_ocr:
                        extra_kwargs["enable_ocr"] = True
                    res = await run_in_threadpool(
                        convert_fn,
                        input_path,
                        output_path,
                        ext,
                        safe_name,
                        manufacturer,
                        per_model,
                        protocol,
                        category,
                        address_offset,
                        forced_write,
                        tag,
                        sunspec_mode,
                        sunspec_base,
                        sunspec_ports,
                        address_convention,
                        norm_byte_order,
                        sort_registers,
                        deduplicate_policy,
                        canonicalize_units,
                        extract_units_from_name,
                        emit_classic_ini,
                        verify_loopback,
                        **extra_kwargs,
                    )
                    results_by_idx[idx] = BatchConvertItemResponse(
                        filename=safe_name,
                        success=True,
                        is_valid=bool(res.get("is_valid")),
                        output_filename=res.get("filename"),
                        register_count=int(res.get("register_count", 0)),
                        extracted_count=int(res.get("extracted_count", 0)),
                        csv_content=str(res.get("csv_content", "")),
                        ini_content=res.get("ini_content"),
                        ini_filename=res.get("ini_filename"),
                        scorecard=res.get("scorecard"),
                    )
                except HTTPException as exc:
                    results_by_idx[idx] = BatchConvertItemResponse(
                        filename=safe_name,
                        success=False,
                        error=str(exc.detail),
                    )
                except Exception:
                    results_by_idx[idx] = BatchConvertItemResponse(
                        filename=safe_name,
                        success=False,
                        error="Conversion failed for uploaded file.",
                    )

        results = [results_by_idx[i] for i in range(len(files)) if i in results_by_idx]

        succeeded = sum(1 for item in results if item.success)
        failed = len(results) - succeeded
        return BatchConvertResponse(
            success=succeeded > 0 and failed == 0,
            total_files=len(results),
            succeeded=succeeded,
            failed=failed,
            results=results,
        )
    finally:
        with anyio.CancelScope(shield=True):
            for idx, upload in enumerate(files):
                if idx not in closed_indices:
                    closed_indices.add(idx)
                    with contextlib.suppress(Exception):
                        await upload.close()


__all__ = ["MAX_BATCH_FILES", "convert_batch", "convert_file", "router"]
