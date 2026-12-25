"""System health, audit trail, knowledge stats, and Web Studio root routes."""

from __future__ import annotations

import json
import logging
import os
from collections import deque
from typing import Any

from fastapi import APIRouter
from fastapi.responses import FileResponse

from DefFileGenerator._version import __version__
from web.middleware import UploadRoute
from web.schemas import HealthResponse
from web.services import library_cache as _library_cache
from web.services.hooks import app_override

logger = logging.getLogger("DefFileGenerator.web")

router = APIRouter(route_class=UploadRoute)


@router.get("/api/health", response_model=HealthResponse)
def health_check() -> HealthResponse:
    layout = app_override("_library_layout", _library_cache._library_layout)()
    prod_dir = str(layout.production)
    defs_dir = str(layout.definitions)
    count_fn = app_override("_get_directory_csv_count", _library_cache._get_directory_csv_count)
    prod_count = count_fn(prod_dir) if os.path.exists(prod_dir) else 0
    defs_count = count_fn(defs_dir) if os.path.exists(defs_dir) else 0
    return HealthResponse(
        status="ok",
        version=__version__,
        stats={
            "production_models": prod_count,
            "definitions_models": defs_count,
            "total_certified_models": prod_count,
        },
    )


@router.get("/api/audit-trail")
def get_audit_trail(limit: int = 50) -> list[dict[str, Any]]:
    """Returns the latest operational audit records from the immutable audit trail."""
    if limit <= 0:
        return []
    safe_limit = min(limit, 1000)
    layout = app_override("_library_layout", _library_cache._library_layout)()
    log_path = str(layout.root / "logs" / "audit_trail" / "audit_log.jsonl")
    if not os.path.exists(log_path):
        return []

    events: deque[dict[str, Any]] = deque(maxlen=safe_limit)
    try:
        with open(log_path, encoding="utf-8") as f:
            for line in f:
                stripped = line.strip()
                if not stripped:
                    continue
                try:
                    item = json.loads(stripped)
                    if isinstance(item, dict):
                        events.append(item)
                except ValueError:
                    continue
        return list(reversed(events))
    except OSError as e:
        logger.warning("Could not read audit log: %s", e)
        return []


@router.get("/api/knowledge-stats")
def get_knowledge_stats() -> dict[str, Any]:
    """Returns statistics from the semantic dataset knowledge base (cached by mtime/size)."""
    layout = app_override("_library_layout", _library_cache._library_layout)()
    kb_path = str(layout.root / "DefFileGenerator" / "dataset_knowledge.json")
    if not os.path.exists(kb_path):
        return {"total_mappings": 0, "unique_tags": 0}

    try:
        resolved_kb = os.path.realpath(kb_path)
        st = os.stat(resolved_kb)
        with _library_cache._LIBRARY_CACHE_LOCK:
            cached = _library_cache._KNOWLEDGE_STATS_CACHE.get(resolved_kb)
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
        with _library_cache._LIBRARY_CACHE_LOCK:
            _library_cache._KNOWLEDGE_STATS_CACHE[resolved_kb] = (
                st.st_mtime_ns,
                st.st_size,
                payload,
            )
        return dict(payload)
    except Exception as e:
        logger.warning("Could not read knowledge stats: %s", e)
        return {"total_mappings": 0, "unique_tags": 0}


_STATIC_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), "static")


@router.get("/", response_model=None)
def read_root() -> FileResponse | dict[str, str]:
    static_dir = str(app_override("static_dir", _STATIC_DIR))
    index_path = os.path.join(static_dir, "index.html")
    if os.path.exists(index_path):
        return FileResponse(index_path)
    return {"message": "WebdynSunPM API server running. Frontend assets not found."}


__all__ = ["get_audit_trail", "get_knowledge_stats", "health_check", "read_root", "router"]
