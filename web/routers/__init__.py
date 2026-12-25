"""Modular FastAPI APIRouter collection for WebdynSunPM Studio."""

from __future__ import annotations

from web.routers.catalog import router as catalog_router
from web.routers.convert import router as convert_router
from web.routers.inspector import router as inspector_router
from web.routers.lab import router as lab_router
from web.routers.system import router as system_router
from web.routers.validation import router as validation_router

__all__ = [
    "catalog_router",
    "convert_router",
    "inspector_router",
    "lab_router",
    "system_router",
    "validation_router",
]
