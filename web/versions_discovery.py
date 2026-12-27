"""Version control, duplicate detection, and autonomous discovery Web Studio routes."""

from __future__ import annotations

import logging
import os
import tempfile
from pathlib import Path, PureWindowsPath
from typing import TYPE_CHECKING, Any

import anyio
from fastapi import APIRouter, File, Form, HTTPException, UploadFile

from DefFileGenerator.discovery.models import ExportTarget
from web.middleware import UploadRoute, _sanitize_upload_filename
from web.schemas import (
    CommitRequest,
    DiscoveryLookupRequest,
    DiscoveryResponse,
    RestoreRequest,
)
from web.services.hooks import app_override
from web.services.library_cache import (
    _WORKSPACE_ROOT,
    _current_upload_limits,
    _get_version_control,
)

if TYPE_CHECKING:
    from DefFileGenerator.discovery.orchestrator import AutonomousPipelineResult

logger = logging.getLogger("DefFileGenerator.web")

_SENSITIVE_REPO_TREES = frozenset(
    {
        "catalog",
        "definitions_history",
        "deffilegenerator",
        "docs",
        "examples",
        "logs",
        "scripts",
        "sources",
        "tests",
        "web",
    }
)

router = APIRouter(route_class=UploadRoute)


def _confine_path(raw_path: str, *, allow_temp: bool = False) -> str:
    """Resolve raw_path and ensure it stays within safe workspace or temp subdirectories."""

    candidate = Path(raw_path)
    windows_path = PureWindowsPath(raw_path)
    if (
        not raw_path
        or "\x00" in raw_path
        or raw_path.startswith("\\\\")
        or raw_path.startswith("//")
        or windows_path.drive.startswith("\\\\")
        or (windows_path.drive and not candidate.is_absolute())
        or ".." in windows_path.parts
    ):
        raise HTTPException(status_code=400, detail="Invalid or unsafe path.")

    workspace_root = _WORKSPACE_ROOT.resolve()
    if not candidate.is_absolute():
        candidate = workspace_root / candidate
    resolved = candidate.resolve()

    temp_root = Path(tempfile.gettempdir()).resolve()
    in_temp_subdir = allow_temp and (temp_root in resolved.parents)
    in_workspace_subdir = workspace_root in resolved.parents

    if not in_workspace_subdir and not in_temp_subdir:
        raise HTTPException(status_code=403, detail="Path outside allowed workspace boundaries.")

    if in_workspace_subdir:
        rel_parts = resolved.relative_to(workspace_root).parts
        if rel_parts and (
            rel_parts[0].startswith(".")
            or rel_parts[0].casefold() in _SENSITIVE_REPO_TREES
            or any(part.casefold() == "sources" for part in rel_parts)
        ):
            raise HTTPException(
                status_code=403,
                detail="Path points to a restricted workspace directory.",
            )

    return str(resolved)


def _validate_commit_id(commit_id: str) -> str:
    if (
        not commit_id
        or any(c in commit_id for c in "/\\\x00")
        or ".." in commit_id
        or not commit_id.replace("-", "").replace("_", "").isalnum()
    ):
        raise HTTPException(status_code=400, detail="Invalid commit identifier.")
    return commit_id


def _validate_version_filename(file_name: str | None) -> str | None:
    if file_name is None:
        return None
    if not file_name or any(c in file_name for c in "/\\\x00") or ".." in file_name:
        raise HTTPException(status_code=400, detail="Invalid definition filename.")
    return file_name


def _parse_discovery_target(target: str) -> ExportTarget:
    try:
        return ExportTarget(target)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail="Unknown discovery target.") from exc


def _build_discovery_response(result: AutonomousPipelineResult) -> DiscoveryResponse:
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


@router.get("/api/versions")
def get_version_history(limit: int = 50, file_name: str | None = None) -> list[dict[str, Any]]:
    """Returns the version control commit history log."""

    validated_name = _validate_version_filename(file_name)
    if limit <= 0:
        return []
    safe_limit = min(limit, 1000)
    vc = app_override("_get_version_control", _get_version_control)()
    try:
        return vc.log(limit=safe_limit, file_name=validated_name)
    except ValueError:
        logger.exception("Invalid version history query")
        raise HTTPException(status_code=400, detail="Invalid version history query.") from None


@router.get("/api/versions/{commit_id}")
def get_version_commit(commit_id: str) -> dict[str, Any]:
    """Returns detailed metadata and file manifest for a specific commit."""

    _validate_commit_id(commit_id)
    vc = app_override("_get_version_control", _get_version_control)()
    try:
        commit = vc.get_commit(commit_id)
        return commit.to_dict()
    except KeyError:
        raise HTTPException(status_code=404, detail="Requested commit was not found.") from None
    except ValueError:
        logger.exception("Invalid version commit lookup for %s", commit_id)
        raise HTTPException(status_code=400, detail="Invalid commit identifier.") from None


@router.get("/api/versions/{commit_id}/diff")
def get_version_diff(
    commit_id: str, target: str | None = None, file_name: str | None = None
) -> dict[str, Any]:
    """Returns semantic diff of registers between commits."""

    _validate_commit_id(commit_id)
    if target is not None:
        _validate_commit_id(target)
    validated_name = _validate_version_filename(file_name)
    vc = app_override("_get_version_control", _get_version_control)()
    try:
        return vc.diff(commit_id_a=commit_id, commit_id_b=target, file_name=validated_name)
    except (KeyError, FileNotFoundError):
        raise HTTPException(status_code=404, detail="Requested commit was not found.") from None
    except ValueError:
        logger.exception("Invalid version diff query for commit %s", commit_id)
        raise HTTPException(status_code=400, detail="Invalid version diff request.") from None


@router.post("/api/versions/commit")
def create_version_commit(payload: CommitRequest) -> dict[str, Any]:
    """Creates a new version commit snapshot."""

    safe_path = _confine_path(payload.path, allow_temp=False)
    vc = app_override("_get_version_control", _get_version_control)()
    tags = [t.strip() for t in payload.tag.split(",") if t.strip()] if payload.tag else None
    try:
        commit = vc.commit(
            source_dir=safe_path,
            message=payload.message,
            author=payload.author or "Web API User",
            tags=tags,
        )
        return commit.to_dict()
    except (KeyError, FileNotFoundError):
        logger.exception("Version commit source not found")
        raise HTTPException(status_code=404, detail="Commit target directory not found.") from None
    except (ValueError, NotADirectoryError):
        logger.exception("Invalid version commit request")
        raise HTTPException(status_code=400, detail="Invalid version commit request.") from None
    except Exception:
        logger.exception("Failed to create version commit")
        raise HTTPException(status_code=400, detail="Failed to create version commit.") from None


@router.post("/api/versions/restore")
def restore_version_commit(payload: RestoreRequest) -> dict[str, Any]:
    """Restores definitions from a past commit."""

    _validate_commit_id(payload.commit_id)
    validated_name = _validate_version_filename(payload.file_name)
    safe_target = _confine_path(payload.target_dir, allow_temp=False)
    vc = app_override("_get_version_control", _get_version_control)()
    try:
        restored = vc.restore(
            commit_id=payload.commit_id,
            target_dir=safe_target,
            file_name=validated_name,
        )
        return {
            "success": True,
            "commit_id": payload.commit_id,
            "target_dir": payload.target_dir,
            "restored_count": len(restored),
            "restored_files": [f.name for f in restored[:100]],
        }
    except (KeyError, FileNotFoundError):
        logger.exception("Restore commit or requested file not found")
        raise HTTPException(status_code=404, detail="Commit or requested file not found.") from None
    except (ValueError, NotADirectoryError):
        logger.exception("Invalid version restore request")
        raise HTTPException(status_code=400, detail="Invalid version restore request.") from None
    except Exception:
        logger.exception("Failed to restore version commit")
        raise HTTPException(status_code=400, detail="Failed to restore version commit.") from None


@router.get("/api/duplicates")
def get_duplicates_report(path: str = "production") -> dict[str, Any]:
    """Returns comprehensive duplicate detection analysis."""

    safe_path = _confine_path(path, allow_temp=False)
    if not Path(safe_path).is_dir():
        raise HTTPException(status_code=404, detail="Target directory not found.")
    from DefFileGenerator.duplicate_detector import DuplicateDetector

    detector = DuplicateDetector(safe_path)
    report = detector.scan()
    payload = report.to_dict()
    workspace_root = _WORKSPACE_ROOT.resolve()
    try:
        payload["target_directory"] = (
            Path(safe_path).resolve().relative_to(workspace_root).as_posix()
        )
    except ValueError:
        payload["target_directory"] = Path(safe_path).name
    return payload


@router.post("/api/discovery/lookup", response_model=DiscoveryResponse)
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
    orchestrator = await anyio.to_thread.run_sync(WorkflowOrchestrator)

    result = await orchestrator.run(
        query=clean_query,
        target=target_enum,
        enable_ocr=payload.get_enable_ocr(),
    )
    return _build_discovery_response(result)


@router.post("/api/discovery/upload", response_model=DiscoveryResponse)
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
    max_upload_bytes, upload_chunk_bytes = _current_upload_limits()
    chunks = bytearray()
    try:
        while True:
            chunk = await file.read(upload_chunk_bytes)
            if not chunk:
                break
            if len(chunks) + len(chunk) > max_upload_bytes:
                raise HTTPException(
                    status_code=413,
                    detail=f"Uploaded file exceeds the {max_upload_bytes // (1024 * 1024)} MiB limit.",
                )
            chunks.extend(chunk)
    finally:
        with anyio.CancelScope(shield=True):
            await file.close()
    file_bytes = bytes(chunks)
    effective_query = query.strip()
    effective_ocr = ocr_fallback if ocr_fallback is not None else enable_ocr

    from DefFileGenerator.discovery.orchestrator import WorkflowOrchestrator

    orchestrator = await anyio.to_thread.run_sync(WorkflowOrchestrator)

    result = await orchestrator.run(
        query=effective_query,
        target=target_enum,
        enable_ocr=effective_ocr,
        override_file_bytes=file_bytes,
        override_filename=safe_filename,
    )
    return _build_discovery_response(result)


__all__ = [
    "_SENSITIVE_REPO_TREES",
    "_build_discovery_response",
    "_confine_path",
    "_parse_discovery_target",
    "_validate_commit_id",
    "_validate_version_filename",
    "create_version_commit",
    "discovery_lookup",
    "discovery_upload",
    "get_duplicates_report",
    "get_version_commit",
    "get_version_diff",
    "get_version_history",
    "restore_version_commit",
    "router",
]
