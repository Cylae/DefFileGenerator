#!/usr/bin/env python3
"""Convert tab facade combining UI layout, background compilation workers, and preview handlers."""

from __future__ import annotations

from typing import Any

from .convert_preview import ConvertPreviewMixin
from .convert_ui import ConvertTabUIMixin
from .convert_worker import ConvertWorkerMixin

HAS_CUSTOMTKINTER = False
ctk: Any = None
try:
    import customtkinter as _ctk

    ctk = _ctk
    HAS_CUSTOMTKINTER = True
except ImportError:
    pass


class ConvertTabMixin(ConvertTabUIMixin, ConvertWorkerMixin, ConvertPreviewMixin):
    """Unified Convert Datasheet tab mixin preserving all public Convert tab behaviors."""
