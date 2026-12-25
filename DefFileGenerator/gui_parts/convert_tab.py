#!/usr/bin/env python3
"""Convert tab UI builder and background conversion/preview handlers."""

from __future__ import annotations

import contextlib
import logging
import os
import queue
import re
import shutil
import subprocess  # nosec: B404
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import TYPE_CHECKING, Any

from DefFileGenerator.def_gen import (
    Generator,
    GeneratorConfig,
    ValidationReport,
    peek_generator,
    run_generator,
)
from DefFileGenerator.extractor import Extractor
from DefFileGenerator.io_utils import definition_preview, paths_refer_to_same_file

from .metadata import _inspect_excel_sheets, infer_metadata_from_path, is_customtkinter_enabled

logger = logging.getLogger("DefFileGenerator.gui")

HAS_CUSTOMTKINTER = False
ctk: Any = None
try:
    import customtkinter as _ctk

    ctk = _ctk
    HAS_CUSTOMTKINTER = True
except ImportError:
    pass


class ConvertTabMixin:
    """Mixin providing the Convert Datasheet tab and preview table actions."""

    if TYPE_CHECKING:
        _sheet_inspect_token: int
        is_processing: bool
        _last_inspected_path: str | None
        last_generated_file: str | None

    def __getattr__(self, name: str) -> Any:
        raise AttributeError(name)

    def _build_convert_tab(self) -> None:
        parent = self.tab_convert
        use_ctk = is_customtkinter_enabled(self, HAS_CUSTOMTKINTER)

        # Section 1: File Ingestion Frame
        file_frame = (
            ctk.CTkFrame(parent, corner_radius=8)
            if use_ctk
            else ttk.LabelFrame(parent, text="Source Documentation File")
        )
        file_frame.pack(fill="x", padx=12, pady=(8, 6))

        if use_ctk:
            lbl_file = ctk.CTkLabel(
                file_frame,
                text="Source File (PDF, Excel .xlsx, CSV, XML) :",
                font=ctk.CTkFont(weight="bold"),
            )
            lbl_file.grid(row=0, column=0, sticky="w", padx=14, pady=(10, 2))

            self.entry_input_file = ctk.CTkEntry(
                file_frame,
                placeholder_text="Select, paste (Ctrl+V), or drag a file path...",
                width=620,
            )
            self.entry_input_file.grid(row=1, column=0, padx=14, pady=(0, 6), sticky="ew")
            self.entry_input_file.bind("<KeyRelease>", self._on_input_path_changed)
            self.entry_input_file.bind("<FocusOut>", self._on_input_path_changed)

            btn_browse_in = ctk.CTkButton(
                file_frame, text="📂 Browse...", width=120, command=self._browse_input_file
            )
            btn_browse_in.grid(row=1, column=1, padx=(0, 14), pady=(0, 6))

            sheet_box = ctk.CTkFrame(file_frame, fg_color="transparent")
            sheet_box.grid(row=2, column=0, columnspan=2, sticky="ew", padx=14, pady=(0, 10))

            lbl_sheet = ctk.CTkLabel(
                sheet_box,
                text="Worksheet (Excel) :",
                font=ctk.CTkFont(weight="bold"),
            )
            lbl_sheet.pack(side="left", padx=(0, 8))

            self.opt_sheet = ctk.CTkOptionMenu(
                sheet_box,
                values=["📄 All Sheets (Merged)"],
                width=340,
            )
            self.opt_sheet.set("📄 All Sheets (Merged)")
            self.opt_sheet.pack(side="left")

            file_frame.columnconfigure(0, weight=1)
        else:
            top_file_box = ttk.Frame(file_frame)
            top_file_box.pack(fill="x", padx=10, pady=(8, 4))
            self.entry_input_file = ttk.Entry(top_file_box, width=80)
            self.entry_input_file.pack(side="left", fill="x", expand=True, padx=(0, 8))
            self.entry_input_file.bind("<KeyRelease>", self._on_input_path_changed)
            self.entry_input_file.bind("<FocusOut>", self._on_input_path_changed)
            btn_browse_in = ttk.Button(
                top_file_box, text="📂 Browse...", command=self._browse_input_file
            )
            btn_browse_in.pack(side="right")

            sheet_box = ttk.Frame(file_frame)
            sheet_box.pack(fill="x", padx=10, pady=(0, 8))
            ttk.Label(sheet_box, text="Worksheet (Excel) :").pack(side="left", padx=(0, 8))
            self.opt_sheet = ttk.Combobox(
                sheet_box, values=["📄 All Sheets (Merged)"], state="readonly", width=40
            )
            self.opt_sheet.set("📄 All Sheets (Merged)")
            self.opt_sheet.pack(side="left")

        # Section 2: Parameters Grid Frame
        params_frame = (
            ctk.CTkFrame(parent, corner_radius=8)
            if use_ctk
            else ttk.LabelFrame(parent, text="WebdynSunPM Parameters")
        )
        params_frame.pack(fill="x", padx=12, pady=6)

        if use_ctk:
            # Row 0: Manufacturer & Model
            ctk.CTkLabel(params_frame, text="Manufacturer *").grid(
                row=0, column=0, sticky="w", padx=14, pady=(10, 2)
            )
            self.entry_mfg = ctk.CTkEntry(params_frame, placeholder_text="Ex: Huawei, ABB, SMA")
            self.entry_mfg.insert(0, "Huawei")
            self.entry_mfg.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 8))

            ctk.CTkLabel(params_frame, text="Model *").grid(
                row=0, column=1, sticky="w", padx=14, pady=(10, 2)
            )
            self.entry_model = ctk.CTkEntry(params_frame, placeholder_text="Ex: SUN2000-50KTL")
            self.entry_model.insert(0, "SUN2000")
            self.entry_model.grid(row=1, column=1, sticky="ew", padx=14, pady=(0, 8))

            # Row 1: Protocol & Category
            ctk.CTkLabel(params_frame, text="Protocol").grid(
                row=2, column=0, sticky="w", padx=14, pady=(4, 2)
            )
            self.opt_protocol = ctk.CTkOptionMenu(
                params_frame, values=["Modbus", "modbusTCP", "modbusRTU"]
            )
            self.opt_protocol.set("Modbus")
            self.opt_protocol.grid(row=3, column=0, sticky="ew", padx=14, pady=(0, 8))

            ctk.CTkLabel(params_frame, text="Category").grid(
                row=2, column=1, sticky="w", padx=14, pady=(4, 2)
            )
            self.opt_category = ctk.CTkOptionMenu(
                params_frame,
                values=[
                    "Inverter",
                    "Meter",
                    "Sensor",
                    "Battery",
                    "WeatherStation",
                    "Tracker",
                    "Other",
                ],
            )
            self.opt_category.set("Inverter")
            self.opt_category.grid(row=3, column=1, sticky="ew", padx=14, pady=(0, 8))

            # Row 2: Address Offset & Output File
            ctk.CTkLabel(params_frame, text="Address Offset").grid(
                row=4, column=0, sticky="w", padx=14, pady=(4, 2)
            )
            self.entry_offset = ctk.CTkEntry(params_frame, placeholder_text="0")
            self.entry_offset.insert(0, "0")
            self.entry_offset.grid(row=5, column=0, sticky="ew", padx=14, pady=(0, 12))

            ctk.CTkLabel(params_frame, text="Output File (.csv) :").grid(
                row=4, column=1, sticky="w", padx=14, pady=(4, 2)
            )
            out_box = ctk.CTkFrame(params_frame, fg_color="transparent")
            out_box.grid(row=5, column=1, sticky="ew", padx=14, pady=(0, 12))
            self.entry_output_file = ctk.CTkEntry(
                out_box, placeholder_text="Auto-generated or custom"
            )
            self.entry_output_file.pack(side="left", fill="x", expand=True, padx=(0, 8))
            btn_browse_out = ctk.CTkButton(
                out_box, text="Save as...", width=110, command=self._browse_output_file
            )
            btn_browse_out.pack(side="right")

            params_frame.columnconfigure(0, weight=1)
            params_frame.columnconfigure(1, weight=1)
        else:
            # Row 0: Manufacturer & Model
            ttk.Label(params_frame, text="Manufacturer *").grid(
                row=0, column=0, sticky="w", padx=10, pady=(8, 2)
            )
            self.entry_mfg = ttk.Entry(params_frame)
            self.entry_mfg.insert(0, "Huawei")
            self.entry_mfg.grid(row=1, column=0, sticky="ew", padx=10, pady=(0, 6))

            ttk.Label(params_frame, text="Model *").grid(
                row=0, column=1, sticky="w", padx=10, pady=(8, 2)
            )
            self.entry_model = ttk.Entry(params_frame)
            self.entry_model.insert(0, "SUN2000")
            self.entry_model.grid(row=1, column=1, sticky="ew", padx=10, pady=(0, 6))

            # Row 1: Protocol & Category
            ttk.Label(params_frame, text="Protocol").grid(
                row=2, column=0, sticky="w", padx=10, pady=(4, 2)
            )
            self.opt_protocol = ttk.Combobox(
                params_frame, values=["Modbus", "modbusTCP", "modbusRTU"], state="readonly"
            )
            self.opt_protocol.set("Modbus")
            self.opt_protocol.grid(row=3, column=0, sticky="ew", padx=10, pady=(0, 6))

            ttk.Label(params_frame, text="Category").grid(
                row=2, column=1, sticky="w", padx=10, pady=(4, 2)
            )
            self.opt_category = ttk.Combobox(
                params_frame,
                values=[
                    "Inverter",
                    "Meter",
                    "Sensor",
                    "Battery",
                    "WeatherStation",
                    "Tracker",
                    "Other",
                ],
                state="readonly",
            )
            self.opt_category.set("Inverter")
            self.opt_category.grid(row=3, column=1, sticky="ew", padx=10, pady=(0, 6))

            # Row 2: Address Offset & Output File
            ttk.Label(params_frame, text="Address Offset").grid(
                row=4, column=0, sticky="w", padx=10, pady=(4, 2)
            )
            self.entry_offset = ttk.Entry(params_frame)
            self.entry_offset.insert(0, "0")
            self.entry_offset.grid(row=5, column=0, sticky="ew", padx=10, pady=(0, 10))

            ttk.Label(params_frame, text="Output File (.csv) :").grid(
                row=4, column=1, sticky="w", padx=10, pady=(4, 2)
            )
            out_box = ttk.Frame(params_frame)
            out_box.grid(row=5, column=1, sticky="ew", padx=10, pady=(0, 10))
            self.entry_output_file = ttk.Entry(out_box)
            self.entry_output_file.pack(side="left", fill="x", expand=True, padx=(0, 6))
            btn_browse_out = ttk.Button(
                out_box, text="Save as...", command=self._browse_output_file
            )
            btn_browse_out.pack(side="right")

            params_frame.columnconfigure(0, weight=1)
            params_frame.columnconfigure(1, weight=1)

        # Section 3: Action & Progress Bar
        action_frame = (
            ctk.CTkFrame(parent, fg_color="transparent") if use_ctk else ttk.Frame(parent)
        )
        action_frame.pack(fill="x", padx=12, pady=4)

        if use_ctk:
            self.btn_convert = ctk.CTkButton(
                action_frame,
                text="⚡ Extract & Generate WebdynSunPM Definition File",
                font=ctk.CTkFont(size=13, weight="bold"),
                height=38,
                command=self._start_conversion_thread,
            )
            self.btn_convert.pack(side="left", fill="x", expand=True, padx=(0, 8))

            self.btn_reset = ctk.CTkButton(
                action_frame,
                text="🔄 Reset",
                width=80,
                height=38,
                fg_color="#475569",
                hover_color="#334155",
                command=self._reset_form,
            )
            self.btn_reset.pack(side="left", padx=(0, 10))

            self.progress_bar: Any = ctk.CTkProgressBar(
                action_frame, mode="indeterminate", width=200
            )
            self.progress_bar.pack(side="right", padx=4)
            self.progress_bar.set(0)
        else:
            self.btn_convert = ttk.Button(
                action_frame,
                text="⚡ Extract & Generate WebdynSunPM Definition File",
                command=self._start_conversion_thread,
            )
            self.btn_convert.pack(side="left", fill="x", expand=True, padx=(0, 8))

            self.btn_reset = ttk.Button(
                action_frame,
                text="🔄 Reset",
                command=self._reset_form,
            )
            self.btn_reset.pack(side="left", padx=(0, 8))

            self.progress_bar = ttk.Progressbar(action_frame, mode="indeterminate", length=200)
            self.progress_bar.pack(side="right", padx=4)

        # Section 4: Results Preview & Quick Action Bar
        results_header = (
            ctk.CTkFrame(parent, fg_color="transparent") if use_ctk else ttk.Frame(parent)
        )
        results_header.pack(fill="x", padx=14, pady=(6, 2))

        if use_ctk:
            self.lbl_results_badge = ctk.CTkLabel(
                results_header,
                text="No registers extracted yet",
                font=ctk.CTkFont(weight="bold"),
            )
            self.lbl_results_badge.pack(side="left")

            self.btn_open_file = ctk.CTkButton(
                results_header,
                text="📄 Open CSV File",
                width=140,
                state="disabled",
                command=self._open_last_generated_file,
            )
            self.btn_open_file.pack(side="right", padx=(6, 0))

            self.btn_open_folder = ctk.CTkButton(
                results_header,
                text="📁 Open Folder",
                width=120,
                state="disabled",
                command=self._open_output_folder,
            )
            self.btn_open_folder.pack(side="right", padx=(6, 0))

            self.btn_copy_csv = ctk.CTkButton(
                results_header,
                text="📋 Copy CSV",
                width=100,
                state="disabled",
                command=self._copy_csv_to_clipboard,
            )
            self.btn_copy_csv.pack(side="right", padx=(6, 0))
        else:
            self.lbl_results_badge = ttk.Label(
                results_header,
                text="No registers extracted yet",
                font=("Segoe UI", 9, "bold"),
            )
            self.lbl_results_badge.pack(side="left")

            self.btn_open_file = ttk.Button(
                results_header,
                text="📄 Open CSV File",
                state="disabled",
                command=self._open_last_generated_file,
            )
            self.btn_open_file.pack(side="right", padx=(6, 0))

            self.btn_open_folder = ttk.Button(
                results_header,
                text="📁 Open Folder",
                state="disabled",
                command=self._open_output_folder,
            )
            self.btn_open_folder.pack(side="right", padx=(6, 0))

            self.btn_copy_csv = ttk.Button(
                results_header,
                text="📋 Copy CSV",
                state="disabled",
                command=self._copy_csv_to_clipboard,
            )
            self.btn_copy_csv.pack(side="right", padx=(6, 0))

        # Live Search & Filter Bar
        search_frame = (
            ctk.CTkFrame(parent, fg_color="transparent") if use_ctk else ttk.Frame(parent)
        )
        search_frame.pack(fill="x", padx=14, pady=(2, 4))

        if use_ctk:
            self.entry_search = ctk.CTkEntry(
                search_frame,
                placeholder_text="🔍 Filter registers (Name, Tag, Address, Type, Unit)...",
                width=360,
            )
            self.entry_search.pack(side="left", fill="x", expand=True, padx=(0, 8))
            self.entry_search.bind("<KeyRelease>", self._on_search_filter_changed)

            self.btn_clear_search = ctk.CTkButton(
                search_frame,
                text="✖ Clear",
                width=70,
                command=self._clear_search_filter,
            )
            self.btn_clear_search.pack(side="left", padx=(0, 10))

            self.lbl_filter_count = ctk.CTkLabel(
                search_frame,
                text="",
                font=ctk.CTkFont(size=11, weight="bold"),
                text_color="#38BDF8",
            )
            self.lbl_filter_count.pack(side="right")
        else:
            self.entry_search = ttk.Entry(search_frame)
            self.entry_search.pack(side="left", fill="x", expand=True, padx=(0, 8))
            self.entry_search.bind("<KeyRelease>", self._on_search_filter_changed)

            self.btn_clear_search = ttk.Button(
                search_frame, text="Clear", command=self._clear_search_filter
            )
            self.btn_clear_search.pack(side="left", padx=(0, 10))

            self.lbl_filter_count = ttk.Label(search_frame, text="", font=("Segoe UI", 9, "bold"))
            self.lbl_filter_count.pack(side="right")

        # Preview Treeview Table
        tree_container = ttk.Frame(parent)
        tree_container.pack(fill="both", expand=True, padx=12, pady=(4, 8))

        columns = (
            "index",
            "info1",
            "address",
            "type",
            "name",
            "tag",
            "coefa",
            "coefb",
            "unit",
            "action",
        )
        self.tree_preview = ttk.Treeview(
            tree_container, columns=columns, show="headings", selectmode="browse"
        )

        headers = [
            ("#", 45),
            ("RegType", 75),
            ("Address", 90),
            ("Type", 80),
            ("Parameter name", 260),
            ("Tag", 140),
            ("CoefA", 75),
            ("CoefB", 65),
            ("Unit", 65),
            ("Access", 60),
        ]
        for col, (name, width) in zip(columns, headers, strict=False):
            self.tree_preview.heading(col, text=name)
            self.tree_preview.column(col, width=width, anchor="w" if col == "name" else "center")

        scrollbar_y = ttk.Scrollbar(
            tree_container, orient="vertical", command=self.tree_preview.yview
        )
        scrollbar_x = ttk.Scrollbar(
            tree_container, orient="horizontal", command=self.tree_preview.xview
        )
        self.tree_preview.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)

        scrollbar_y.pack(side="right", fill="y")
        scrollbar_x.pack(side="bottom", fill="x")
        self.tree_preview.pack(fill="both", expand=True)
        self.tree_preview.bind("<Double-1>", self._on_tree_row_double_click)

    def _set_sheet_options(self, options: list[str]) -> None:
        """Updates the worksheet selector options safely across CTk and ttk backends."""
        if not hasattr(self, "opt_sheet") or self._closing:
            return
        if is_customtkinter_enabled(self, HAS_CUSTOMTKINTER):
            self.opt_sheet.configure(values=options)
            self.opt_sheet.set(options[0])
        else:
            self.opt_sheet["values"] = options
            self.opt_sheet.set(options[0])

    def _apply_excel_sheet_options(self, token: int, sheets: list[str]) -> None:
        """Applies inspected Excel sheet names only if the request token is still current."""
        if self._closing or token != self._sheet_inspect_token:
            return
        self.excel_sheet_names = list(sheets)
        if sheets:
            options = ["📄 All Sheets (Merged)"] + [f"📑 {s}" for s in sheets]
        else:
            options = ["📄 All Sheets (Merged)"]
        self._set_sheet_options(options)

    def _enqueue_ui_call(self, callback: Any, *args: Any) -> None:
        """Queues a UI callback safely from any worker thread for main-thread execution."""
        if self._closing:
            return
        ui_queue = getattr(self, "_ui_queue", None)
        if ui_queue is None:
            with contextlib.suppress(RuntimeError, tk.TclError):
                self.root.after(0, callback, *args)
            return
        try:
            ui_queue.put_nowait((callback, args))
        except queue.Full:
            with contextlib.suppress(queue.Empty):
                ui_queue.get_nowait()
            with contextlib.suppress(queue.Full):
                ui_queue.put_nowait((callback, args))

    def _drain_ui_queue(self) -> int:
        """Executes queued background worker callbacks on the Tk main thread."""
        if self._closing:
            return 0
        executed = 0
        try:
            while executed < 100 and not self._closing:
                callback, args = self._ui_queue.get_nowait()
                callback(*args)
                executed += 1
        except queue.Empty:
            pass
        return executed

    def _start_excel_sheet_inspection_thread(self, file_path: str, token: int) -> threading.Thread:
        """Inspects Excel workbook sheet names off the UI thread with stale-token pinning."""

        def _worker() -> None:
            inspect_fn = getattr(
                sys.modules.get("DefFileGenerator.gui"),
                "_inspect_excel_sheets",
                _inspect_excel_sheets,
            )
            sheets = inspect_fn(file_path)
            if not self._closing and token == self._sheet_inspect_token:
                self._enqueue_ui_call(self._apply_excel_sheet_options, token, sheets)

        thread = threading.Thread(target=_worker, daemon=True)
        thread.start()
        return thread

    def _apply_inferred_metadata(
        self, file_path: str, *, async_sheets: bool = False
    ) -> threading.Thread | None:
        """Applies intelligent parameter auto-detection to fields and populates worksheet dropdown."""
        if not file_path or not os.path.exists(file_path):
            return None
        meta = infer_metadata_from_path(file_path)
        self.entry_mfg.delete(0, tk.END)
        self.entry_mfg.insert(0, meta["manufacturer"])
        self.entry_model.delete(0, tk.END)
        self.entry_model.insert(0, meta["model"])
        if hasattr(self, "opt_category"):
            self.opt_category.set(meta["category"])
        if hasattr(self, "opt_protocol"):
            self.opt_protocol.set(meta["protocol"])
        self.entry_output_file.delete(0, tk.END)
        self.entry_output_file.insert(0, meta["output_path"])

        self._sheet_inspect_token += 1
        token = self._sheet_inspect_token
        sheet_thread: threading.Thread | None = None

        # Populate Excel worksheet dropdown dynamically
        if hasattr(self, "opt_sheet"):
            ext = os.path.splitext(file_path)[1].lower()
            if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
                if async_sheets:
                    self.excel_sheet_names = []
                    self._set_sheet_options(["⏳ Loading sheets..."])
                    sheet_thread = self._start_excel_sheet_inspection_thread(file_path, token)
                else:
                    sheets = _inspect_excel_sheets(file_path)
                    self._apply_excel_sheet_options(token, sheets)
            else:
                self.excel_sheet_names = []
                self._set_sheet_options(["📄 Entire Document"])

        logger.info(
            "Auto-detected equipment: %s %s [%s, %s] -> %s",
            meta["manufacturer"],
            meta["model"],
            meta["category"],
            meta["protocol"],
            os.path.basename(meta["output_path"]),
        )
        return sheet_thread

    def _browse_input_file(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Select Modbus documentation",
            filetypes=[
                ("All supported formats", "*.pdf;*.xlsx;*.xlsm;*.xltx;*.xltm;*.csv;*.xml;*.json"),
                ("PDF Documents", "*.pdf"),
                ("Excel Workbooks", "*.xlsx;*.xlsm;*.xltx;*.xltm"),
                ("CSV Files", "*.csv"),
                ("XML Files", "*.xml"),
                ("JSON Files", "*.json"),
                ("All files", "*.*"),
            ],
        )
        if file_path:
            self.entry_input_file.delete(0, tk.END)
            self.entry_input_file.insert(0, file_path)
            self._last_inspected_path = file_path
            self._apply_inferred_metadata(file_path, async_sheets=True)

    def _on_input_path_changed(self, event: Any = None) -> None:
        raw_val = self.entry_input_file.get().strip()
        clean_val = raw_val.strip("\"'")
        if not clean_val or clean_val == self._last_inspected_path:
            return
        if os.path.isfile(clean_val):
            self._last_inspected_path = clean_val
            if clean_val != raw_val:
                self.entry_input_file.delete(0, tk.END)
                self.entry_input_file.insert(0, clean_val)
            self._apply_inferred_metadata(clean_val, async_sheets=True)

    def _browse_output_file(self) -> None:
        file_path = filedialog.asksaveasfilename(
            title="Save WebdynSunPM definition",
            defaultextension=".csv",
            filetypes=[
                ("WebdynSunPM CSV Definition File", "*.csv"),
                ("All files", "*.*"),
            ],
        )
        if file_path:
            self.entry_output_file.delete(0, tk.END)
            self.entry_output_file.insert(0, file_path)

    def _start_conversion_thread(self) -> None:
        """Launches conversion in a background thread to prevent UI freezing."""
        if self.is_processing:
            return

        input_path = self.entry_input_file.get().strip().strip("\"'")
        if not input_path:
            messagebox.showwarning("Missing file", "Please select a source file.")
            return

        if not os.path.exists(input_path):
            messagebox.showerror("Error", f"The source file does not exist:\n{input_path}")
            return

        mfg = self.entry_mfg.get().strip() or "Manufacturer"
        model = self.entry_model.get().strip() or "Model"
        protocol = self.opt_protocol.get() if hasattr(self, "opt_protocol") else "Modbus"
        category = self.opt_category.get() if hasattr(self, "opt_category") else "Inverter"

        # Determine optional sheet
        sheet_param: str | None = None
        if hasattr(self, "opt_sheet"):
            sheet_val = self.opt_sheet.get()
            if sheet_val and not sheet_val.startswith(("📄", "⏳")):
                sheet_param = sheet_val.replace("📑 ", "").strip()

        try:
            offset = int(self.entry_offset.get().strip() or "0")
        except ValueError:
            messagebox.showerror("Invalid offset", "The address offset must be an integer.")
            return

        output_path = self.entry_output_file.get().strip().strip("\"'")
        if not output_path:
            clean_mfg = re.sub(r"[^a-zA-Z0-9]", "_", mfg).lower()
            clean_model = re.sub(r"[^a-zA-Z0-9]", "_", model).lower()
            dir_name = os.path.dirname(input_path) or os.getcwd()
            output_path = os.path.join(dir_name, f"{clean_mfg}_{clean_model}_definition.csv")
            self.entry_output_file.delete(0, tk.END)
            self.entry_output_file.insert(0, output_path)

        if paths_refer_to_same_file(input_path, output_path):
            messagebox.showerror(
                "Invalid output file", "Choose an output file different from the source document."
            )
            return
        if os.path.exists(output_path) and not messagebox.askyesno(
            "Overwrite output file",
            f"The output file already exists:\n{output_path}\n\nReplace it?",
        ):
            return

        # Update UI state to processing
        self.is_processing = True
        self.btn_convert.configure(state="disabled")
        if hasattr(self, "btn_reset"):
            self.btn_reset.configure(state="disabled")
        if hasattr(self, "progress_bar"):
            self.progress_bar.start()
        self.lbl_results_badge.configure(text="Processing... Extracting Modbus tables...")

        # Clear existing preview rows
        for item in self.tree_preview.get_children():
            self.tree_preview.delete(item)

        thread = threading.Thread(
            target=self._run_conversion_worker,
            args=(input_path, output_path, mfg, model, protocol, category, offset, sheet_param),
            daemon=True,
        )
        thread.start()

    def _run_conversion_worker(
        self,
        input_path: str,
        output_path: str,
        mfg: str,
        model: str,
        protocol: str,
        category: str,
        offset: int,
        sheet_name: str | None = None,
    ) -> None:
        """Worker executing in background thread."""
        ext = os.path.splitext(input_path)[1].lower()
        extractor = Extractor()
        raw_data: Any = iter([])

        try:
            if paths_refer_to_same_file(input_path, output_path):
                raise ValueError("The output file must differ from the source document.")
            logger.info("Starting extraction from: %s (sheet=%s)", input_path, sheet_name)
            if ext in [".xlsx", ".xls", ".xlsm", ".xltx", ".xltm"]:
                raw_data = extractor.extract_from_excel(input_path, sheet_name=sheet_name)
            elif ext == ".pdf":
                raw_data = extractor.extract_from_pdf(input_path)
            elif ext == ".csv":
                raw_data = extractor.extract_from_csv(input_path)
            elif ext == ".xml":
                raw_data = extractor.extract_from_xml(input_path)
            elif ext == ".json":
                raw_data = extractor.extract_from_json(input_path)
            else:
                raise ValueError(f"Unsupported format: {ext}")

            has_data, raw_data_peeked = peek_generator(raw_data)
            if not has_data:
                raise RuntimeError(
                    "No usable data table detected in this document.\n"
                    "Ensure the document contains textual tables and not image scans."
                )

            mapped_gen = extractor.map_and_clean(raw_data_peeked, offset)
            has_regs, mapped_peeked = peek_generator(mapped_gen)
            if not has_regs:
                raise RuntimeError(
                    "No register could be mapped to standard Modbus fields.\n\n"
                    "Possible explanations:\n"
                    "• The document is a mechanical installation manual or product brochure without Modbus registers.\n"
                    "• The document does not contain usable register columns (addresses, types, names)."
                )

            full_mapped = list(mapped_peeked)

            config = GeneratorConfig(
                input_file=input_path,
                output=output_path,
                manufacturer=mfg,
                model=model,
                protocol=protocol,
                category=category,
                address_offset=0,  # Already applied in map_and_clean
                strict_validation=True,
            )

            run_gen_fn = getattr(
                sys.modules.get("DefFileGenerator.gui"), "run_generator", run_generator
            )
            if run_gen_fn(config, input_data=full_mapped) is False:
                raise RuntimeError("Definition generation failed. See the logs for details.")

            # Validation of the generated file
            generator = Generator()
            report = generator.validate_csv_detailed(output_path, strict=True)
            if not report.is_valid:
                raise RuntimeError("The generated definition failed strict validation.")
            with open(output_path, encoding="utf-8-sig") as generated:
                preview_rows = definition_preview(generated.read(), limit=1000)

            if not self._closing:
                self._enqueue_ui_call(
                    self._on_conversion_success, output_path, preview_rows, report
                )

        except Exception as exc:
            logger.exception("Conversion failed")
            if not self._closing:
                self._enqueue_ui_call(self._on_conversion_error, str(exc))

    def _on_conversion_success(
        self, output_path: str, mapped_rows: list[dict[str, Any]], report: ValidationReport
    ) -> None:
        try:
            self.is_processing = False
            self.btn_convert.configure(state="normal")
            if hasattr(self, "btn_reset"):
                self.btn_reset.configure(state="normal")
            if hasattr(self, "progress_bar"):
                self.progress_bar.stop()
                if hasattr(self.progress_bar, "set"):
                    self.progress_bar.set(1.0)

            self.last_generated_file = output_path
            self.btn_open_file.configure(state="normal")
            self.btn_open_folder.configure(state="normal")
            self.btn_copy_csv.configure(state="normal")

            self.extracted_rows = list(mapped_rows)
            self.current_preview_rows = list(mapped_rows)

            count = report.register_count
            status_text = (
                f"✅ Success: {count:,} registers generated · 100% Valid WebdynSunPM File"
                if report.is_valid
                else f"⚠️ Partial success: {count:,} registers generated · {len(report.issues)} issue(s)"
            )
            self.lbl_results_badge.configure(text=status_text)

            self.entry_search.delete(0, tk.END)
            self._populate_preview_table(self.current_preview_rows)

            messagebox.showinfo(
                "Generation Successful",
                f"The WebdynSunPM definition file was successfully generated:\n\n{output_path}\n\n"
                f"Generated registers: {count:,}\nValidation status: {'VALID' if report.is_valid else 'WARNING'}",
            )
        except Exception as exc:
            logger.exception("Error updating display")
            messagebox.showerror(
                "Display Error",
                f"Error displaying results in interface:\n{exc}",
            )

    def _on_conversion_error(self, error_msg: str) -> None:
        self.is_processing = False
        self.btn_convert.configure(state="normal")
        if hasattr(self, "btn_reset"):
            self.btn_reset.configure(state="normal")
        if hasattr(self, "progress_bar"):
            self.progress_bar.stop()
            if hasattr(self.progress_bar, "set"):
                self.progress_bar.set(0)
        self.lbl_results_badge.configure(text=f"❌ Error : {error_msg}")

        guidance = ""
        if "No register could be mapped" in error_msg:
            guidance = (
                "\n\n💡 Helpful Tips:\n"
                "• For Excel workbooks with multiple tabs, try selecting a specific sheet from the 'Worksheet' dropdown.\n"
                "• Check that the source document contains Modbus register tables and not just brochures.\n"
                "• Detailed diagnostic logs are available in the 'Console & Logs' tab."
            )
        elif "No usable data table" in error_msg:
            guidance = (
                "\n\n💡 Helpful Tips:\n"
                "• Ensure this PDF contains selectable text (not scanned raster images).\n"
                "• If scanned, apply OCR before processing.\n"
                "• Check the 'Console & Logs' tab for step-by-step extraction logs."
            )
        messagebox.showerror(
            "Extraction Error", f"Unable to extract registers:\n\n{error_msg}{guidance}"
        )

    def _focus_search(self, event: Any = None) -> str:
        """Sets focus to the register search bar."""
        if hasattr(self, "entry_search"):
            self.entry_search.focus_set()
            if hasattr(self.entry_search, "select_range"):
                self.entry_search.select_range(0, tk.END)
        return "break"

    def _populate_preview_table(self, rows: list[dict[str, Any]]) -> None:
        """Populates the preview table with given rows and updates count badge."""
        for item in self.tree_preview.get_children():
            self.tree_preview.delete(item)

        limit = min(len(rows), 1000)
        for idx, row in enumerate(rows[:limit], start=1):
            self.tree_preview.insert(
                "",
                "end",
                values=(
                    idx,
                    row.get("RegisterType", "Holding"),
                    row.get("Address", ""),
                    row.get("Type", "U16"),
                    row.get("Name", ""),
                    row.get("Tag", ""),
                    row.get("Factor", "1"),
                    row.get("Offset", "0"),
                    row.get("Unit", ""),
                    row.get("Action", "4"),
                ),
            )

        total = len(self.extracted_rows)
        current = len(rows)
        if total == 0:
            badge_text = ""
        elif current == total:
            badge_text = (
                f"📊 {total:,} registers displayed"
                if total <= 1000
                else f"📊 Showing 1,000 of {total:,} registers"
            )
        else:
            badge_text = f"🔍 {current:,} / {total:,} matching registers"

        if hasattr(self, "lbl_filter_count"):
            self.lbl_filter_count.configure(text=badge_text)

    def _on_search_filter_changed(self, event: Any = None) -> None:
        """Filters the register preview table in real-time as user types."""
        query = self.entry_search.get().strip().lower()
        if not query:
            self.current_preview_rows = list(self.extracted_rows)
        else:
            tokens = query.split()

            def row_matches(r: dict[str, Any]) -> bool:
                combined = " ".join(
                    [
                        str(r.get("Name", "")),
                        str(r.get("Tag", "")),
                        str(r.get("Address", "")),
                        str(r.get("Type", "")),
                        str(r.get("Unit", "")),
                        str(r.get("RegisterType", "")),
                        str(r.get("Action", "")),
                    ]
                ).lower()
                return all(t in combined for t in tokens)

            self.current_preview_rows = [r for r in self.extracted_rows if row_matches(r)]

        self._populate_preview_table(self.current_preview_rows)

    def _clear_search_filter(self) -> None:
        """Clears search input and restores full register list."""
        self.entry_search.delete(0, tk.END)
        self._on_search_filter_changed()

    def _reset_form(self) -> None:
        """Resets all fields, clears registers and restores initial state."""
        self.entry_input_file.delete(0, tk.END)
        self.entry_output_file.delete(0, tk.END)
        self.entry_mfg.delete(0, tk.END)
        self.entry_mfg.insert(0, "Huawei")
        self.entry_model.delete(0, tk.END)
        self.entry_model.insert(0, "SUN2000")
        self.entry_offset.delete(0, tk.END)
        self.entry_offset.insert(0, "0")
        if hasattr(self, "opt_category"):
            self.opt_category.set("Inverter")
        if hasattr(self, "opt_protocol"):
            self.opt_protocol.set("Modbus")
        self._sheet_inspect_token += 1
        self.excel_sheet_names = []
        if hasattr(self, "opt_sheet"):
            self._set_sheet_options(["📄 All Sheets (Merged)"])

        self.extracted_rows = []
        self.current_preview_rows = []
        self.last_generated_file = None
        self._last_inspected_path = None
        self._clear_search_filter()
        self.lbl_results_badge.configure(text="No registers extracted yet")
        self.btn_open_file.configure(state="disabled")
        self.btn_open_folder.configure(state="disabled")
        self.btn_copy_csv.configure(state="disabled")
        if hasattr(self, "progress_bar") and hasattr(self.progress_bar, "set"):
            self.progress_bar.set(0)

    def _on_tree_row_double_click(self, event: Any = None) -> None:
        """Opens a quick detail dialog for the selected register."""
        selection = self.tree_preview.selection()
        if not selection:
            return
        item_vals = self.tree_preview.item(selection[0], "values")
        if not item_vals:
            return
        idx, reg_type, addr, d_type, name, tag, coefa, coefb, unit, action = item_vals
        action_labels = {
            "0": "Reserved / Default",
            "1": "Write / Command",
            "2": "Read / Write",
            "4": "Read-only Telemetry",
            "8": "Parameter / Setting",
            "9": "Alarm / Status",
            "10": "Constant",
        }
        action_desc = action_labels.get(str(action).strip(), "Custom Action")
        info = (
            f"📋 Register #{idx} Details\n"
            f"----------------------------------------\n"
            f"• Parameter Name : {name}\n"
            f"• Webdyn Tag     : {tag}\n"
            f"• Modbus Address : {addr} (FC {reg_type})\n"
            f"• Data Type      : {d_type}\n"
            f"• Scale Factor A : {coefa}\n"
            f"• Offset B       : {coefb}\n"
            f"• Unit           : {unit or 'None'}\n"
            f"• Access Action  : {action} ({action_desc})"
        )
        messagebox.showinfo("Register Information", info)

    def _open_last_generated_file(self) -> None:
        if self.last_generated_file and os.path.exists(self.last_generated_file):
            try:
                if sys.platform == "win32":
                    os.startfile(self.last_generated_file)  # nosec: B606
                elif sys.platform == "darwin":
                    subprocess.run(["/usr/bin/open", self.last_generated_file], check=False)  # nosec: B603
                else:
                    opener = shutil.which("xdg-open")
                    if opener:
                        subprocess.run([opener, self.last_generated_file], check=False)  # nosec: B603
            except OSError as exc:
                messagebox.showerror("Open File Error", f"Could not open file:\n{exc}")

    def _open_output_folder(self) -> None:
        if self.last_generated_file and os.path.exists(self.last_generated_file):
            folder = os.path.dirname(os.path.abspath(self.last_generated_file))
            try:
                if sys.platform == "win32":
                    os.startfile(folder)  # nosec: B606
                elif sys.platform == "darwin":
                    subprocess.run(["/usr/bin/open", folder], check=False)  # nosec: B603
                else:
                    opener = shutil.which("xdg-open")
                    if opener:
                        subprocess.run([opener, folder], check=False)  # nosec: B603
            except OSError as exc:
                messagebox.showerror("Open Folder Error", f"Could not open folder:\n{exc}")

    def _copy_csv_to_clipboard(self) -> None:
        if self.last_generated_file and os.path.exists(self.last_generated_file):
            try:
                with open(self.last_generated_file, encoding="utf-8-sig") as f:
                    content = f.read()
                self.root.clipboard_clear()
                self.root.clipboard_append(content)
                messagebox.showinfo(
                    "Copied", "The definition CSV content has been copied to the clipboard."
                )
            except OSError as exc:
                messagebox.showerror("Copy Error", f"Could not read definition file:\n{exc}")
