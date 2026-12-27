#!/usr/bin/env python3
"""Convert tab UI layout builder supporting CustomTkinter and standard Tkinter."""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk
from typing import Any

from DefFileGenerator.core.backends.base import BackendRegistry
from DefFileGenerator.core.protocol_intel import (
    VALID_ADDRESS_CONVENTIONS,
    VALID_BYTE_ORDERS,
    VALID_DEDUPLICATE_POLICIES,
)

from .metadata import is_customtkinter_enabled
from .scorecard_panel import create_scorecard_banner

HAS_CUSTOMTKINTER = False
ctk: Any = None
try:
    import customtkinter as _ctk

    ctk = _ctk
    HAS_CUSTOMTKINTER = True
except ImportError:
    pass


class ConvertTabUIMixin:
    """UI builder mixin for the Convert Datasheet tab and Compiler Options."""

    def __getattr__(self, name: str) -> Any:
        raise AttributeError(name)

    def _build_convert_tab(self) -> None:
        parent = self.tab_convert
        use_ctk = is_customtkinter_enabled(self, HAS_CUSTOMTKINTER)

        self._build_file_ingestion_section(parent, use_ctk)
        self._build_parameters_section(parent, use_ctk)
        self._build_compiler_options_section(parent, use_ctk)
        self._build_action_progress_section(parent, use_ctk)
        self._build_results_and_scorecard_section(parent, use_ctk)
        self._build_preview_table_section(parent, use_ctk)

    def _build_file_ingestion_section(self, parent: Any, use_ctk: bool) -> None:
        file_frame = (
            ctk.CTkFrame(parent, corner_radius=8)
            if use_ctk
            else ttk.LabelFrame(parent, text="Source Documentation File")
        )
        file_frame.pack(fill="x", padx=12, pady=(6, 4))

        if use_ctk:
            lbl_file = ctk.CTkLabel(
                file_frame,
                text="Source File (PDF, Excel, CSV/TSV/TXT, XML/JSON/YAML, DOCX/MD/HTML) :",
                font=ctk.CTkFont(weight="bold"),
            )
            lbl_file.grid(row=0, column=0, sticky="w", padx=14, pady=(8, 2))

            self.entry_input_file = ctk.CTkEntry(
                file_frame,
                placeholder_text="Select, paste (Ctrl+V), or drag a file path...",
                width=620,
            )
            self.entry_input_file.grid(row=1, column=0, padx=14, pady=(0, 4), sticky="ew")
            self.entry_input_file.bind("<KeyRelease>", self._on_input_path_changed)
            self.entry_input_file.bind("<FocusOut>", self._on_input_path_changed)

            btn_browse_in = ctk.CTkButton(
                file_frame, text="📂 Browse...", width=120, command=self._browse_input_file
            )
            btn_browse_in.grid(row=1, column=1, padx=(0, 14), pady=(0, 4))

            sheet_box = ctk.CTkFrame(file_frame, fg_color="transparent")
            sheet_box.grid(row=2, column=0, columnspan=2, sticky="ew", padx=14, pady=(0, 8))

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
            top_file_box.pack(fill="x", padx=10, pady=(6, 4))
            self.entry_input_file = ttk.Entry(top_file_box, width=80)
            self.entry_input_file.pack(side="left", fill="x", expand=True, padx=(0, 8))
            self.entry_input_file.bind("<KeyRelease>", self._on_input_path_changed)
            self.entry_input_file.bind("<FocusOut>", self._on_input_path_changed)
            btn_browse_in = ttk.Button(
                top_file_box, text="📂 Browse...", command=self._browse_input_file
            )
            btn_browse_in.pack(side="right")

            sheet_box = ttk.Frame(file_frame)
            sheet_box.pack(fill="x", padx=10, pady=(0, 6))
            ttk.Label(sheet_box, text="Worksheet (Excel) :").pack(side="left", padx=(0, 8))
            self.opt_sheet = ttk.Combobox(
                sheet_box, values=["📄 All Sheets (Merged)"], state="readonly", width=40
            )
            self.opt_sheet.set("📄 All Sheets (Merged)")
            self.opt_sheet.pack(side="left")

    def _build_parameters_section(self, parent: Any, use_ctk: bool) -> None:
        params_frame = (
            ctk.CTkFrame(parent, corner_radius=8)
            if use_ctk
            else ttk.LabelFrame(parent, text="WebdynSunPM Parameters")
        )
        params_frame.pack(fill="x", padx=12, pady=4)

        if use_ctk:
            ctk.CTkLabel(params_frame, text="Manufacturer *").grid(
                row=0, column=0, sticky="w", padx=14, pady=(6, 1)
            )
            self.entry_mfg = ctk.CTkEntry(params_frame, placeholder_text="Ex: Huawei, ABB, SMA")
            self.entry_mfg.insert(0, "Huawei")
            self.entry_mfg.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 4))

            ctk.CTkLabel(params_frame, text="Model *").grid(
                row=0, column=1, sticky="w", padx=14, pady=(6, 1)
            )
            self.entry_model = ctk.CTkEntry(params_frame, placeholder_text="Ex: SUN2000-50KTL")
            self.entry_model.insert(0, "SUN2000")
            self.entry_model.grid(row=1, column=1, sticky="ew", padx=14, pady=(0, 4))

            ctk.CTkLabel(params_frame, text="Protocol").grid(
                row=2, column=0, sticky="w", padx=14, pady=(2, 1)
            )
            self.opt_protocol = ctk.CTkOptionMenu(
                params_frame, values=["Modbus", "modbusTCP", "modbusRTU"]
            )
            self.opt_protocol.set("Modbus")
            self.opt_protocol.grid(row=3, column=0, sticky="ew", padx=14, pady=(0, 4))

            ctk.CTkLabel(params_frame, text="Category").grid(
                row=2, column=1, sticky="w", padx=14, pady=(2, 1)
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
            self.opt_category.grid(row=3, column=1, sticky="ew", padx=14, pady=(0, 4))

            ctk.CTkLabel(params_frame, text="Address Offset").grid(
                row=4, column=0, sticky="w", padx=14, pady=(2, 1)
            )
            self.entry_offset = ctk.CTkEntry(params_frame, placeholder_text="0")
            self.entry_offset.insert(0, "0")
            self.entry_offset.grid(row=5, column=0, sticky="ew", padx=14, pady=(0, 8))

            ctk.CTkLabel(params_frame, text="Output File (.csv) :").grid(
                row=4, column=1, sticky="w", padx=14, pady=(2, 1)
            )
            out_box = ctk.CTkFrame(params_frame, fg_color="transparent")
            out_box.grid(row=5, column=1, sticky="ew", padx=14, pady=(0, 8))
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
            ttk.Label(params_frame, text="Manufacturer *").grid(
                row=0, column=0, sticky="w", padx=10, pady=(4, 1)
            )
            self.entry_mfg = ttk.Entry(params_frame)
            self.entry_mfg.insert(0, "Huawei")
            self.entry_mfg.grid(row=1, column=0, sticky="ew", padx=10, pady=(0, 4))

            ttk.Label(params_frame, text="Model *").grid(
                row=0, column=1, sticky="w", padx=10, pady=(4, 1)
            )
            self.entry_model = ttk.Entry(params_frame)
            self.entry_model.insert(0, "SUN2000")
            self.entry_model.grid(row=1, column=1, sticky="ew", padx=10, pady=(0, 4))

            ttk.Label(params_frame, text="Protocol").grid(
                row=2, column=0, sticky="w", padx=10, pady=(2, 1)
            )
            self.opt_protocol = ttk.Combobox(
                params_frame, values=["Modbus", "modbusTCP", "modbusRTU"], state="readonly"
            )
            self.opt_protocol.set("Modbus")
            self.opt_protocol.grid(row=3, column=0, sticky="ew", padx=10, pady=(0, 4))

            ttk.Label(params_frame, text="Category").grid(
                row=2, column=1, sticky="w", padx=10, pady=(2, 1)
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
            self.opt_category.grid(row=3, column=1, sticky="ew", padx=10, pady=(0, 4))

            ttk.Label(params_frame, text="Address Offset").grid(
                row=4, column=0, sticky="w", padx=10, pady=(2, 1)
            )
            self.entry_offset = ttk.Entry(params_frame)
            self.entry_offset.insert(0, "0")
            self.entry_offset.grid(row=5, column=0, sticky="ew", padx=10, pady=(0, 6))

            ttk.Label(params_frame, text="Output File (.csv) :").grid(
                row=4, column=1, sticky="w", padx=10, pady=(2, 1)
            )
            out_box = ttk.Frame(params_frame)
            out_box.grid(row=5, column=1, sticky="ew", padx=10, pady=(0, 6))
            self.entry_output_file = ttk.Entry(out_box)
            self.entry_output_file.pack(side="left", fill="x", expand=True, padx=(0, 6))
            btn_browse_out = ttk.Button(
                out_box, text="Save as...", command=self._browse_output_file
            )
            btn_browse_out.pack(side="right")

            params_frame.columnconfigure(0, weight=1)
            params_frame.columnconfigure(1, weight=1)

    def _build_compiler_options_section(self, parent: Any, use_ctk: bool) -> None:
        """Build DefinitionCompiler & CompileOptions parity controls."""
        comp_frame = (
            ctk.CTkFrame(parent, corner_radius=8)
            if use_ctk
            else ttk.LabelFrame(parent, text="DefinitionCompiler & Protocol Options")
        )
        comp_frame.pack(fill="x", padx=12, pady=4)

        self.var_sort_registers = tk.BooleanVar(master=self.root, value=False)
        self.var_canonicalize_units = tk.BooleanVar(master=self.root, value=True)
        self.var_emit_classic_ini = tk.BooleanVar(master=self.root, value=False)
        self.var_verify_loopback = tk.BooleanVar(master=self.root, value=False)
        self.var_enable_ocr = tk.BooleanVar(master=self.root, value=False)

        all_targets = BackendRegistry.default().list_targets()
        self.export_target_vars = {
            target: tk.BooleanVar(master=self.root, value=False) for target in all_targets
        }

        addr_choices = list(VALID_ADDRESS_CONVENTIONS)
        byte_choices = ["Auto (Native)", *VALID_BYTE_ORDERS]
        dedup_choices = list(VALID_DEDUPLICATE_POLICIES)

        if use_ctk:
            row0 = ctk.CTkFrame(comp_frame, fg_color="transparent")
            row0.pack(fill="x", padx=12, pady=(6, 2))

            ctk.CTkLabel(row0, text="Addr Conv:").pack(side="left", padx=(0, 4))
            self.opt_addr_convention = ctk.CTkOptionMenu(row0, values=addr_choices, width=120)
            self.opt_addr_convention.set("none")
            self.opt_addr_convention.pack(side="left", padx=(0, 12))

            ctk.CTkLabel(row0, text="Byte Order:").pack(side="left", padx=(0, 4))
            self.opt_byte_order = ctk.CTkOptionMenu(row0, values=byte_choices, width=130)
            self.opt_byte_order.set("Auto (Native)")
            self.opt_byte_order.pack(side="left", padx=(0, 12))

            ctk.CTkLabel(row0, text="Duplicates:").pack(side="left", padx=(0, 4))
            self.opt_dedup_policy = ctk.CTkOptionMenu(row0, values=dedup_choices, width=100)
            self.opt_dedup_policy.set("warn")
            self.opt_dedup_policy.pack(side="left", padx=(0, 12))

            self.btn_export_targets = ctk.CTkButton(
                row0,
                text="🎯 Export Targets (0)",
                width=165,
                command=self._open_export_targets_dialog,
            )
            self.btn_export_targets.pack(side="right")

            row1 = ctk.CTkFrame(comp_frame, fg_color="transparent")
            row1.pack(fill="x", padx=12, pady=(2, 6))

            self.chk_sort_registers = ctk.CTkCheckBox(
                row1, text="Sort Registers", variable=self.var_sort_registers
            )
            self.chk_sort_registers.pack(side="left", padx=(0, 14))

            self.chk_canonicalize_units = ctk.CTkCheckBox(
                row1, text="Canonical Units", variable=self.var_canonicalize_units
            )
            self.chk_canonicalize_units.pack(side="left", padx=(0, 14))

            self.chk_emit_classic_ini = ctk.CTkCheckBox(
                row1, text="Emit Classic .ini", variable=self.var_emit_classic_ini
            )
            self.chk_emit_classic_ini.pack(side="left", padx=(0, 14))

            self.chk_verify_loopback = ctk.CTkCheckBox(
                row1, text="Verify Loopback (Sim)", variable=self.var_verify_loopback
            )
            self.chk_verify_loopback.pack(side="left", padx=(0, 14))

            self.chk_enable_ocr = ctk.CTkCheckBox(
                row1, text="Enable OCR", variable=self.var_enable_ocr
            )
            self.chk_enable_ocr.pack(side="left")
        else:
            row0 = ttk.Frame(comp_frame)
            row0.pack(fill="x", padx=10, pady=(4, 2))

            ttk.Label(row0, text="Addr Conv:").pack(side="left", padx=(0, 4))
            self.opt_addr_convention = ttk.Combobox(
                row0, values=addr_choices, state="readonly", width=12
            )
            self.opt_addr_convention.set("none")
            self.opt_addr_convention.pack(side="left", padx=(0, 10))

            ttk.Label(row0, text="Byte Order:").pack(side="left", padx=(0, 4))
            self.opt_byte_order = ttk.Combobox(
                row0, values=byte_choices, state="readonly", width=13
            )
            self.opt_byte_order.set("Auto (Native)")
            self.opt_byte_order.pack(side="left", padx=(0, 10))

            ttk.Label(row0, text="Duplicates:").pack(side="left", padx=(0, 4))
            self.opt_dedup_policy = ttk.Combobox(
                row0, values=dedup_choices, state="readonly", width=9
            )
            self.opt_dedup_policy.set("warn")
            self.opt_dedup_policy.pack(side="left", padx=(0, 10))

            self.btn_export_targets = ttk.Button(
                row0,
                text="🎯 Export Targets (0)",
                command=self._open_export_targets_dialog,
            )
            self.btn_export_targets.pack(side="right")

            row1 = ttk.Frame(comp_frame)
            row1.pack(fill="x", padx=10, pady=(2, 6))

            self.chk_sort_registers = ttk.Checkbutton(
                row1, text="Sort Registers", variable=self.var_sort_registers
            )
            self.chk_sort_registers.pack(side="left", padx=(0, 10))

            self.chk_canonicalize_units = ttk.Checkbutton(
                row1, text="Canonical Units", variable=self.var_canonicalize_units
            )
            self.chk_canonicalize_units.pack(side="left", padx=(0, 10))

            self.chk_emit_classic_ini = ttk.Checkbutton(
                row1, text="Emit Classic .ini", variable=self.var_emit_classic_ini
            )
            self.chk_emit_classic_ini.pack(side="left", padx=(0, 10))

            self.chk_verify_loopback = ttk.Checkbutton(
                row1, text="Verify Loopback (Sim)", variable=self.var_verify_loopback
            )
            self.chk_verify_loopback.pack(side="left", padx=(0, 10))

            self.chk_enable_ocr = ttk.Checkbutton(
                row1, text="Enable OCR", variable=self.var_enable_ocr
            )
            self.chk_enable_ocr.pack(side="left")

    def _build_action_progress_section(self, parent: Any, use_ctk: bool) -> None:
        action_frame = (
            ctk.CTkFrame(parent, fg_color="transparent") if use_ctk else ttk.Frame(parent)
        )
        action_frame.pack(fill="x", padx=12, pady=4)

        if use_ctk:
            self.btn_convert = ctk.CTkButton(
                action_frame,
                text="⚡ Extract & Compile WebdynSunPM Definition",
                font=ctk.CTkFont(size=13, weight="bold"),
                height=36,
                command=self._start_conversion_thread,
            )
            self.btn_convert.pack(side="left", fill="x", expand=True, padx=(0, 8))

            self.btn_reset = ctk.CTkButton(
                action_frame,
                text="🔄 Reset",
                width=80,
                height=36,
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
                text="⚡ Extract & Compile WebdynSunPM Definition",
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

    def _build_results_and_scorecard_section(self, parent: Any, use_ctk: bool) -> None:
        results_header = (
            ctk.CTkFrame(parent, fg_color="transparent") if use_ctk else ttk.Frame(parent)
        )
        results_header.pack(fill="x", padx=14, pady=(4, 2))

        if use_ctk:
            self.lbl_results_badge = ctk.CTkLabel(
                results_header,
                text="No registers extracted yet",
                font=ctk.CTkFont(weight="bold"),
            )
            self.lbl_results_badge.pack(side="left")

            self.btn_wiring_preview = ctk.CTkButton(
                results_header,
                text="🔌 Wiring",
                width=100,
                state="disabled",
                command=self._open_convert_wiring_preview,
            )
            self.btn_wiring_preview.pack(side="right", padx=(6, 0))

            self.btn_open_file = ctk.CTkButton(
                results_header,
                text="📄 Open CSV",
                width=115,
                state="disabled",
                command=self._open_last_generated_file,
            )
            self.btn_open_file.pack(side="right", padx=(6, 0))

            self.btn_open_folder = ctk.CTkButton(
                results_header,
                text="📁 Open Folder",
                width=115,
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

            self.btn_wiring_preview = ttk.Button(
                results_header,
                text="🔌 Wiring",
                state="disabled",
                command=self._open_convert_wiring_preview,
            )
            self.btn_wiring_preview.pack(side="right", padx=(6, 0))

            self.btn_open_file = ttk.Button(
                results_header,
                text="📄 Open CSV",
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

        self.scorecard_frame, self.lbl_scorecard_headline, self.lbl_scorecard_dims = (
            create_scorecard_banner(parent, use_ctk=use_ctk)
        )
        self.scorecard_frame.pack(fill="x", padx=12, pady=(2, 4))

    def _build_preview_table_section(self, parent: Any, use_ctk: bool) -> None:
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

        tree_container = ttk.Frame(parent)
        tree_container.pack(fill="both", expand=True, padx=12, pady=(2, 8))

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
