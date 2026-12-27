#!/usr/bin/env python3
"""
Windows 11 Native Desktop Application for WebdynSunPM DefFileGenerator.

Provides a fast, robust, and modern graphical user interface designed
specifically for Windows 11 with dark/light theme support, high-DPI scaling,
multi-threaded non-blocking DefinitionCompiler execution, live QualityScorecard
telemetry, Production Catalog Browser, Wiring Diagram Preview, full definition
validation, template generation, and real-time logging.
"""

from __future__ import annotations

import contextlib
import ctypes
import logging
import os
import queue
import sys
import threading as threading
import tkinter as tk
from tkinter import filedialog as filedialog
from tkinter import messagebox as messagebox
from tkinter import ttk as ttk
from typing import Any

# Ensure parent directory is in sys.path to support direct and packaged executions
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from DefFileGenerator._version import __version__
from DefFileGenerator.core.compiler import CompileResult, QualityScorecard
from DefFileGenerator.def_gen import ValidationReport
from DefFileGenerator.def_gen import run_generator as run_generator

# Optional CustomTkinter import
HAS_CUSTOMTKINTER = False
ctk: Any = None
try:
    import customtkinter as _ctk

    ctk = _ctk
    HAS_CUSTOMTKINTER = True
except ImportError:
    pass

# Optional openpyxl import for Excel inspection
HAS_OPENPYXL = False
openpyxl: Any = None
try:
    import openpyxl as _openpyxl

    openpyxl = _openpyxl
    HAS_OPENPYXL = True
except ImportError:
    pass


logger = logging.getLogger("DefFileGenerator.gui")


from DefFileGenerator.gui_parts import (  # noqa: E402
    EQUIPMENT_TEMPLATES as EQUIPMENT_TEMPLATES,
)
from DefFileGenerator.gui_parts import (  # noqa: E402
    CatalogBrowserTabMixin as CatalogBrowserTabMixin,
)
from DefFileGenerator.gui_parts import (  # noqa: E402
    ConvertTabMixin as ConvertTabMixin,
)
from DefFileGenerator.gui_parts import (  # noqa: E402
    QueueLogHandler as QueueLogHandler,
)
from DefFileGenerator.gui_parts import (  # noqa: E402
    TemplatesLogsMixin as TemplatesLogsMixin,
)
from DefFileGenerator.gui_parts import (  # noqa: E402
    ValidatorTabMixin as ValidatorTabMixin,
)
from DefFileGenerator.gui_parts import (  # noqa: E402
    WiringPreviewDialog as WiringPreviewDialog,
)
from DefFileGenerator.gui_parts import (  # noqa: E402
    _has_meta_token as _has_meta_token,
)
from DefFileGenerator.gui_parts import (  # noqa: E402
    _inspect_excel_sheets as _inspect_excel_sheets,
)
from DefFileGenerator.gui_parts import (  # noqa: E402
    infer_metadata_from_path as infer_metadata_from_path,
)
from DefFileGenerator.gui_parts import (  # noqa: E402
    is_customtkinter_enabled as is_customtkinter_enabled,
)


class DefFileGenApp(
    ConvertTabMixin,
    ValidatorTabMixin,
    CatalogBrowserTabMixin,
    TemplatesLogsMixin,
):
    """Main Desktop Application Window designed for Windows 11."""

    _closing: bool = False
    _log_after_id: str | None = None
    _catalog_after_id: str | None = None
    _last_inspected_path: str | None = None
    _sheet_inspect_token: int = 0
    _validation_token: int = 0
    _compile_token: int = 0
    _catalog_token: int = 0
    _catalog_inspect_token: int = 0
    _wiring_token: int = 0
    _is_validating: bool = False
    _is_catalog_loading: bool = False

    def __init__(self, root: tk.Tk | ctk.CTk):
        self.root = root
        self.root.title("WebdynSunPM DefFileGenerator — Windows 11")
        self.root.geometry("1160x860")
        self.root.minsize(960, 700)

        # Bounded logging & UI-thread dispatch queues to prevent UI freeze / Tcl cross-thread crashes
        self.log_queue: queue.Queue[tuple[str, str]] = queue.Queue(maxsize=2000)
        self._ui_queue: queue.Queue[tuple[Any, tuple[Any, ...]]] = queue.Queue(maxsize=256)
        self.log_handler = QueueLogHandler(self.log_queue)
        self.log_handler.setFormatter(
            logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", datefmt="%H:%M:%S")
        )
        logging.getLogger().addHandler(self.log_handler)
        logging.getLogger().setLevel(logging.INFO)

        # State storage
        self.extracted_rows: list[dict[str, Any]] = []
        self.current_preview_rows: list[dict[str, Any]] = []
        self.excel_sheet_names: list[str] = []
        self.last_generated_file: str | None = None
        self.last_generated_ini: str | None = None
        self.last_compile_result: CompileResult | None = None
        self.last_scorecard: QualityScorecard | None = None
        self.last_validation_report: ValidationReport | None = None
        self.is_processing = False
        self._use_ctk: bool = bool(HAS_CUSTOMTKINTER and ctk is not None)
        self._closing = False
        self._log_after_id = None
        self._catalog_after_id = None
        self._last_inspected_path = None
        self._sheet_inspect_token = 0
        self._validation_token = 0
        self._compile_token = 0
        self._catalog_token = 0
        self._catalog_inspect_token = 0
        self._wiring_token = 0
        self._is_validating = False
        self._is_catalog_loading = False
        self._catalog_roots: list[Any] | None = None

        self._configure_styles()
        self._build_ui()
        if hasattr(self.root, "protocol"):
            with contextlib.suppress(Exception):
                self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self._start_log_consumer()
        if hasattr(self.root, "after"):
            with contextlib.suppress(RuntimeError, tk.TclError):
                self._catalog_after_id = self.root.after(150, self._start_catalog_search_thread)

    def _on_close(self) -> None:
        """Detaches logger, cancels pending callbacks, and closes the Tk window cleanly."""
        self._closing = True
        self._sheet_inspect_token += 1
        self._validation_token += 1
        self._compile_token += 1
        self._catalog_token += 1
        self._catalog_inspect_token += 1
        self._wiring_token += 1
        for after_attr in ("_log_after_id", "_catalog_after_id"):
            after_id = getattr(self, after_attr, None)
            if after_id is not None and hasattr(self.root, "after_cancel"):
                with contextlib.suppress(Exception):
                    self.root.after_cancel(after_id)
                setattr(self, after_attr, None)
        with contextlib.suppress(Exception):
            logging.getLogger().removeHandler(self.log_handler)
        with contextlib.suppress(Exception):
            self.root.destroy()

    def _configure_styles(self) -> None:
        """Sets up Windows 11 typography and treeview styles."""
        if self._use_ctk:
            ctk.set_appearance_mode("System")
            ctk.set_default_color_theme("blue")

        style = ttk.Style()
        available = style.theme_names()
        if "vista" in available:
            style.theme_use("vista")
        elif "clam" in available:
            style.theme_use("clam")

        font_main = ("Segoe UI Variable Display", 10)
        font_head = ("Segoe UI Variable Display", 10, "bold")

        style.configure("Treeview", font=font_main, rowheight=26)
        style.configure("Treeview.Heading", font=font_head)

    def _build_ui(self) -> None:
        """Constructs the application layout."""
        use_ctk = self._use_ctk
        self.header_frame = (
            ctk.CTkFrame(self.root, height=54, corner_radius=0)
            if use_ctk
            else tk.Frame(self.root, height=54, bg="#1E293B")
        )
        self.header_frame.pack(side="top", fill="x")

        title_text = "⚡ WebdynSunPM DefFileGenerator"
        subtitle_text = "Windows 11 Edition · DefinitionCompiler & Catalog Studio"
        if use_ctk:
            self.title_label = ctk.CTkLabel(
                self.header_frame,
                text=f"{title_text}  |  {subtitle_text}",
                font=ctk.CTkFont(family="Segoe UI Variable Display", size=14, weight="bold"),
            )
            self.title_label.pack(side="left", padx=20, pady=12)

            self.theme_btn = ctk.CTkButton(
                self.header_frame,
                text="🌓 Theme",
                width=80,
                height=28,
                command=self._toggle_theme,
            )
            self.theme_btn.pack(side="right", padx=20, pady=12)
        else:
            self.title_label = tk.Label(
                self.header_frame,
                text=f"{title_text} - {subtitle_text}",
                font=("Segoe UI", 12, "bold"),
                fg="#FFFFFF",
                bg="#1E293B",
            )
            self.title_label.pack(side="left", padx=20, pady=14)

        if use_ctk:
            self.tabs = ctk.CTkTabview(self.root, corner_radius=10)
            self.tabs.pack(fill="both", expand=True, padx=16, pady=(8, 16))
            self.tab_convert = self.tabs.add("⚡ Conversion & Generation")
            self.tab_validator = self.tabs.add("🛡️ Definition Validator")
            self.tab_catalog = self.tabs.add("📚 Production Catalog")
            self.tab_templates = self.tabs.add("📋 Equipment Templates")
            self.tab_logs = self.tabs.add("📜 Console & Logs")
        else:
            self.tabs = ttk.Notebook(self.root)
            self.tabs.pack(fill="both", expand=True, padx=10, pady=10)
            self.tab_convert = ttk.Frame(self.tabs)
            self.tab_validator = ttk.Frame(self.tabs)
            self.tab_catalog = ttk.Frame(self.tabs)
            self.tab_templates = ttk.Frame(self.tabs)
            self.tab_logs = ttk.Frame(self.tabs)
            self.tabs.add(self.tab_convert, text="Conversion & Generation")
            self.tabs.add(self.tab_validator, text="Validator")
            self.tabs.add(self.tab_catalog, text="Catalog")
            self.tabs.add(self.tab_templates, text="Templates")
            self.tabs.add(self.tab_logs, text="Logs")

        self._build_convert_tab()
        self._build_validator_tab()
        self._build_catalog_tab()
        self._build_templates_tab()
        self._build_logs_tab()

        # Productivity keyboard shortcuts
        self.root.bind("<Control-o>", lambda _e: self._browse_input_file())
        self.root.bind("<Control-Return>", lambda _e: self._start_conversion_thread())
        self.root.bind("<Control-f>", self._focus_search)
        if hasattr(self, "entry_search"):
            self.entry_search.bind("<Escape>", lambda _e: self._clear_search_filter())

    def _toggle_theme(self) -> None:
        """Toggles between Dark and Light mode dynamically."""
        if not self._use_ctk:
            return
        current = ctk.get_appearance_mode()
        new_mode = "Light" if current == "Dark" else "Dark"
        ctk.set_appearance_mode(new_mode)


def main() -> None:
    """Entry point for Windows 11 Desktop Application."""
    if len(sys.argv) > 1 and sys.argv[1] in ("--help", "-h"):
        print("WebdynSunPM Definition Generator - Windows 11 Desktop Application")
        print("Usage: deffilegen-gui [options]")
        print("Options:")
        print("  -h, --help     Show this help message and exit")
        print("  --version      Show program's version number and exit")
        return
    if len(sys.argv) > 1 and sys.argv[1] == "--version":
        print(f"deffilegen-gui {__version__}")
        return

    # Enable Windows High-DPI awareness before creating UI instances
    if sys.platform == "win32":
        with contextlib.suppress(Exception):
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        with contextlib.suppress(Exception):
            ctypes.windll.user32.SetProcessDPIAware()

    root = ctk.CTk() if (HAS_CUSTOMTKINTER and ctk is not None) else tk.Tk()

    _app = DefFileGenApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
