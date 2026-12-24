"""Shared app-level override lookup for decoupled Web Studio routers and services."""

from __future__ import annotations

import sys
from typing import TypeVar

_T = TypeVar("_T")


def app_override(name: str, default: _T) -> _T:
    """Return an attribute patched onto ``web.app`` by callers/tests, or *default*."""
    web_app = sys.modules.get("web.app")
    if web_app is None:
        return default
    return getattr(web_app, name, default)


__all__ = ["app_override"]
