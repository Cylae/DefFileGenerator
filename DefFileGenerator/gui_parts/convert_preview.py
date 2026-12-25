#!/usr/bin/env python3
"""Convert tab preview table, live search, form reset, and quick file actions."""

from __future__ import annotations

import os
import shutil
import subprocess  # nosec: B404
import sys
import tkinter as tk
from pathlib import Path
from tkinter import messagebox
from typing import TYPE_CHECKING, Any

from DefFileGenerator.core.compiler import CompileResult, QualityScorecard

from .metadata import is_customtkinter_enabled
from .scorecard_panel import update_scorecard_banner
from .wiring_preview_dialog import WiringPreviewDialog

HAS_CUSTOMTKINTER = False
ctk: Any = None
try:
    import customtkinter as _ctk

    ctk = _ctk
    HAS_CUSTOMTKINTER = True
except ImportError:
    pass


class ConvertPreviewMixin:
    """Preview table filtering, inspection, reset, and file-action handlers."""

    if TYPE_CHECKING:
        _sheet_inspect_token: int
        _compile_token: int
        _last_inspected_path: str | None
        last_generated_file: str | None
        last_generated_ini: str | None
        last_compile_result: CompileResult | None
        last_scorecard: QualityScorecard | None
        excel_sheet_names: list[str]
        extracted_rows: list[dict[str, Any]]
        current_preview_rows: list[dict[str, Any]]

    def __getattr__(self, name: str) -> Any:
        raise AttributeError(name)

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
        if hasattr(self, "opt_addr_convention"):
            self.opt_addr_convention.set("none")
        if hasattr(self, "opt_byte_order"):
            self.opt_byte_order.set("Auto (Native)")
        if hasattr(self, "opt_dedup_policy"):
            self.opt_dedup_policy.set("warn")
        if hasattr(self, "var_sort_registers"):
            self.var_sort_registers.set(False)
        if hasattr(self, "var_canonicalize_units"):
            self.var_canonicalize_units.set(True)
        if hasattr(self, "var_emit_classic_ini"):
            self.var_emit_classic_ini.set(False)
        if hasattr(self, "var_verify_loopback"):
            self.var_verify_loopback.set(False)
        if hasattr(self, "var_enable_ocr"):
            self.var_enable_ocr.set(False)
        if hasattr(self, "export_target_vars") and isinstance(self.export_target_vars, dict):
            for var in self.export_target_vars.values():
                var.set(False)
            self._update_export_targets_label()

        self._sheet_inspect_token += 1
        self._compile_token += 1
        self.excel_sheet_names = []
        if hasattr(self, "opt_sheet"):
            self._set_sheet_options(["📄 All Sheets (Merged)"])

        self.extracted_rows = []
        self.current_preview_rows = []
        self.last_generated_file = None
        self.last_generated_ini = None
        self.last_compile_result = None
        self.last_scorecard = None
        self._last_inspected_path = None
        self._clear_search_filter()
        self.lbl_results_badge.configure(text="No registers extracted yet")
        self.btn_open_file.configure(state="disabled")
        self.btn_open_folder.configure(state="disabled")
        self.btn_copy_csv.configure(state="disabled")
        if hasattr(self, "btn_wiring_preview"):
            self.btn_wiring_preview.configure(state="disabled")
        if hasattr(self, "lbl_scorecard_headline") and hasattr(self, "lbl_scorecard_dims"):
            update_scorecard_banner(
                self.lbl_scorecard_headline,
                self.lbl_scorecard_dims,
                None,
                use_ctk=is_customtkinter_enabled(self, HAS_CUSTOMTKINTER),
                empty_text="Quality Scorecard: Run conversion or validation to compute score",
            )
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

    def _open_convert_wiring_preview(self) -> WiringPreviewDialog | None:
        """Open the wiring diagram preview dialog for the last generated CSV file."""
        if not self.last_generated_file or not os.path.isfile(self.last_generated_file):
            messagebox.showwarning("Missing CSV", "Generate a definition CSV first.")
            return None
        return WiringPreviewDialog(
            self.root,
            Path(self.last_generated_file),
            use_ctk=is_customtkinter_enabled(self, HAS_CUSTOMTKINTER),
        )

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
