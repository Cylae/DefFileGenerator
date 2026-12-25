#!/usr/bin/env python3
"""Modular GUI components for DefFileGenerator Windows 11 desktop application."""

from __future__ import annotations

from .catalog_browser_tab import CatalogBrowserTabMixin
from .convert_preview import ConvertPreviewMixin
from .convert_tab import ConvertTabMixin
from .convert_ui import ConvertTabUIMixin
from .convert_worker import ConvertWorkerMixin
from .metadata import (
    EQUIPMENT_TEMPLATES,
    QueueLogHandler,
    _has_meta_token,
    _inspect_excel_sheets,
    infer_metadata_from_path,
    is_customtkinter_enabled,
)
from .scorecard_panel import (
    create_scorecard_banner,
    format_scorecard_dimensions,
    format_scorecard_headline,
    scorecard_grade_color,
    update_scorecard_banner,
)
from .templates_logs_tabs import TemplatesLogsMixin
from .validator_tab import ValidatorTabMixin
from .wiring_preview_dialog import (
    WiringPreviewDialog,
    extract_wiring_summary,
    find_existing_wiring_png,
    load_wiring_photo_image,
    render_wiring_diagram_png,
)

__all__ = [
    "EQUIPMENT_TEMPLATES",
    "CatalogBrowserTabMixin",
    "ConvertPreviewMixin",
    "ConvertTabMixin",
    "ConvertTabUIMixin",
    "ConvertWorkerMixin",
    "QueueLogHandler",
    "TemplatesLogsMixin",
    "ValidatorTabMixin",
    "WiringPreviewDialog",
    "_has_meta_token",
    "_inspect_excel_sheets",
    "create_scorecard_banner",
    "extract_wiring_summary",
    "find_existing_wiring_png",
    "format_scorecard_dimensions",
    "format_scorecard_headline",
    "infer_metadata_from_path",
    "is_customtkinter_enabled",
    "load_wiring_photo_image",
    "render_wiring_diagram_png",
    "scorecard_grade_color",
    "update_scorecard_banner",
]
