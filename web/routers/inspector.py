"""Definition inspection, inline spreadsheet revalidation, and CSV download routes."""

from __future__ import annotations

import csv
import io
import os
from typing import Any

from fastapi import APIRouter, HTTPException
from fastapi.responses import FileResponse

from DefFileGenerator.def_gen import Generator
from web.middleware import MAX_WEB_REGISTERS, UploadRoute, _sanitize_upload_filename
from web.schemas import (
    InspectResponse,
    LibrarySource,
    RevalidateDefinitionRequest,
    RevalidateDefinitionResponse,
)
from web.services import documents as _documents
from web.services import library_cache as _library_cache
from web.services.hooks import app_override

router = APIRouter(route_class=UploadRoute)


@router.get("/api/library/{filename}/inspect", response_model=InspectResponse)
def inspect_library_file(
    filename: str, source: LibrarySource | None = None, relative_path: str | None = None
) -> InspectResponse:
    """Returns parsed registers, 5 Pillars status, QualityScorecard, and packing breakdown."""
    resolve_fn = app_override(
        "_resolve_library_definition", _library_cache._resolve_library_definition
    )
    contain_fn = app_override(
        "_ensure_library_path_contained", _library_cache._ensure_library_path_contained
    )
    file_path = resolve_fn(filename, source, relative_path)
    resolved_file_path = contain_fn(file_path)

    from DefFileGenerator.catalog_service import resolve_companion_ini_path
    from DefFileGenerator.core.compiler import compute_quality_scorecard
    from DefFileGenerator.core.models import MAX_DOCUMENT_INPUT_BYTES
    from DefFileGenerator.io_utils import decode_definition_bytes
    from DefFileGenerator.production_governor import verify_file_pillars
    from DefFileGenerator.webdynsun_ini import analyze_webdynsun_ini

    pillars_valid, pillar_issues = verify_file_pillars(resolved_file_path, strict_crlf=True)

    if os.path.getsize(resolved_file_path) > MAX_DOCUMENT_INPUT_BYTES:
        raise HTTPException(status_code=413, detail="Definition file exceeds size limit.")
    try:
        csv_content = decode_definition_bytes(resolved_file_path.read_bytes(), "definition file")
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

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
    gen_cls = app_override("Generator", Generator)
    report = gen_cls().validate_csv_detailed(str(resolved_file_path), strict=True)
    packing_breakdown: dict[str, Any] | None = None
    ini_stats: dict[str, Any] | None = None
    try:
        ini_path = resolve_companion_ini_path(resolved_file_path)
        if (
            not ini_path.is_symlink()
            and ini_path.is_file()
            and ini_path.stat().st_size <= MAX_DOCUMENT_INPUT_BYTES
        ):
            ini_text = decode_definition_bytes(ini_path.read_bytes(), "companion INI")
            ini_stats = analyze_webdynsun_ini(ini_text)
            packing_breakdown = _documents.parse_ini_packing_breakdown(ini_text)
    except (OSError, ValueError):
        ini_stats = None
        packing_breakdown = None
    if packing_breakdown is None:
        packing_breakdown = _documents.compute_ini_packing_breakdown_from_csv(csv_content)
        ini_stats = packing_breakdown
    scorecard = compute_quality_scorecard(csv_content, report, ini_stats=ini_stats).to_dict()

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
        scorecard=scorecard,
        packing_breakdown=packing_breakdown,
    )


@router.post("/api/definition/revalidate", response_model=RevalidateDefinitionResponse)
def revalidate_definition(
    payload: RevalidateDefinitionRequest,
) -> RevalidateDefinitionResponse:
    """Revalidates user-edited definition registers against Apollo 5 Pillars and returns updated CSV."""
    if not payload.registers:
        raise HTTPException(status_code=400, detail="No registers provided in definition.")
    max_regs = int(app_override("MAX_WEB_REGISTERS", MAX_WEB_REGISTERS))
    if len(payload.registers) > max_regs:
        raise HTTPException(
            status_code=400,
            detail=f"Definition exceeds maximum allowed {max_regs} registers.",
        )

    safe_filename = _sanitize_upload_filename(payload.filename, allow_basename=True)
    if not safe_filename.lower().endswith(".csv"):
        safe_filename = _sanitize_upload_filename(safe_filename + ".csv")

    gen_cls = app_override("Generator", Generator)
    result = _documents._revalidate_document(
        safe_filename=safe_filename,
        forced_write=payload.forced_write,
        protocol=payload.protocol,
        category=payload.category,
        manufacturer=payload.manufacturer,
        model=payload.model,
        registers=payload.registers,
        auto_tag=payload.auto_tag,
        generator_cls=gen_cls,
    )
    return RevalidateDefinitionResponse(**result)


@router.get("/api/library/{filename}")
def download_library_file(
    filename: str, source: LibrarySource | None = None, relative_path: str | None = None
) -> FileResponse:
    """Downloads a definition CSV from the production or Definitions library."""
    resolve_fn = app_override(
        "_resolve_library_definition", _library_cache._resolve_library_definition
    )
    file_path = resolve_fn(filename, source, relative_path)
    return FileResponse(
        file_path,
        media_type="text/csv",
        filename=file_path.name,
    )


__all__ = [
    "download_library_file",
    "inspect_library_file",
    "revalidate_definition",
    "router",
]
