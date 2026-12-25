#!/usr/bin/env python3
"""Convert tab background workers for Excel inspection, DefinitionCompiler, and UI queue dispatch."""

from __future__ import annotations

import contextlib
import logging
import os
import queue
import re
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import TYPE_CHECKING, Any
from unittest.mock import patch

from DefFileGenerator.core.compiler import (
    CompileOptions,
    CompileResult,
    DefinitionCompiler,
    QualityScorecard,
    compute_quality_scorecard,
)
from DefFileGenerator.def_gen import ValidationReport
from DefFileGenerator.extractor import SUPPORTED_EXTRACT_EXTENSIONS
from DefFileGenerator.io_utils import definition_preview, paths_refer_to_same_file

from .metadata import _inspect_excel_sheets, infer_metadata_from_path, is_customtkinter_enabled
from .scorecard_panel import update_scorecard_banner

logger = logging.getLogger("DefFileGenerator.gui")

HAS_CUSTOMTKINTER = False
ctk: Any = None
try:
    import customtkinter as _ctk

    ctk = _ctk
    HAS_CUSTOMTKINTER = True
except ImportError:
    pass


def _build_extract_filetypes() -> list[tuple[str, str]]:
    """Build file dialog filters dynamically from SUPPORTED_EXTRACT_EXTENSIONS."""
    all_patterns = ";".join(f"*{ext}" for ext in sorted(SUPPORTED_EXTRACT_EXTENSIONS))
    return [
        ("All supported formats", all_patterns),
        ("PDF Documents", "*.pdf"),
        ("Excel Workbooks", "*.xlsx;*.xls;*.xlsm;*.xltx;*.xltm"),
        ("Delimited / Text", "*.csv;*.tsv;*.txt"),
        ("Structured Data (XML/JSON/YAML)", "*.xml;*.json;*.yaml;*.yml"),
        ("Documents / Markdown / HTML", "*.docx;*.md;*.html;*.htm"),
        ("All files", "*.*"),
    ]


class ConvertWorkerMixin:
    """Background worker & UI queue dispatch mixin for the Convert tab."""

    if TYPE_CHECKING:
        _sheet_inspect_token: int
        _compile_token: int
        _closing: bool
        is_processing: bool
        _last_inspected_path: str | None
        last_generated_file: str | None
        last_generated_ini: str | None
        last_compile_result: CompileResult | None
        last_scorecard: QualityScorecard | None

    def __getattr__(self, name: str) -> Any:
        raise AttributeError(name)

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

        if hasattr(self, "opt_sheet"):
            ext = os.path.splitext(file_path)[1].lower()
            if ext in (".xlsx", ".xls", ".xlsm", ".xltx", ".xltm"):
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
            filetypes=_build_extract_filetypes(),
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

    def _selected_export_targets(self) -> tuple[str, ...]:
        """Return currently selected export backend targets from UI checkboxes."""
        target_vars = getattr(self, "export_target_vars", None)
        if not isinstance(target_vars, dict):
            return ()
        return tuple(sorted(name for name, var in target_vars.items() if bool(var.get())))

    def _update_export_targets_label(self) -> None:
        if hasattr(self, "btn_export_targets"):
            count = len(self._selected_export_targets())
            self.btn_export_targets.configure(text=f"🎯 Export Targets ({count})")

    def _open_export_targets_dialog(self) -> None:
        """Open a lightweight multi-target selection dialog for CompileOptions.export_targets."""
        target_vars = getattr(self, "export_target_vars", None)
        if not isinstance(target_vars, dict) or not target_vars:
            return
        use_ctk = is_customtkinter_enabled(self, HAS_CUSTOMTKINTER)
        try:
            dlg: Any = ctk.CTkToplevel(self.root) if use_ctk else tk.Toplevel(self.root)
            dlg.title("Select Export Targets")
            dlg.geometry("360x340")
            dlg.resizable(False, False)
        except (RuntimeError, tk.TclError):
            return

        def _apply_targets() -> None:
            self._update_export_targets_label()
            dlg.destroy()

        if use_ctk:
            ctk.CTkLabel(
                dlg,
                text="Additional IR v3 Lowering Export Targets",
                font=ctk.CTkFont(size=13, weight="bold"),
            ).pack(anchor="w", padx=14, pady=(12, 8))
            for name in sorted(target_vars):
                ctk.CTkCheckBox(dlg, text=name, variable=target_vars[name]).pack(
                    anchor="w", padx=18, pady=4
                )
            ctk.CTkButton(dlg, text="Apply", command=_apply_targets).pack(pady=12)
        else:
            ttk.Label(
                dlg,
                text="Additional IR v3 Lowering Export Targets",
                font=("Segoe UI", 10, "bold"),
            ).pack(anchor="w", padx=12, pady=(10, 8))
            for name in sorted(target_vars):
                ttk.Checkbutton(dlg, text=name, variable=target_vars[name]).pack(
                    anchor="w", padx=16, pady=3
                )
            ttk.Button(dlg, text="Apply", command=_apply_targets).pack(pady=10)

    def _build_compile_options(
        self,
        *,
        mfg: str,
        model: str,
        protocol: str,
        category: str,
        offset: int,
        sheet_name: str | None,
    ) -> CompileOptions:
        """Assemble a validated CompileOptions object from current Convert tab controls."""
        addr_conv = (
            self.opt_addr_convention.get() if hasattr(self, "opt_addr_convention") else "none"
        )
        raw_byte_order = (
            self.opt_byte_order.get() if hasattr(self, "opt_byte_order") else "Auto (Native)"
        )
        byte_order = (
            None
            if (not raw_byte_order or raw_byte_order.startswith("Auto"))
            else raw_byte_order.strip().upper()
        )
        dedup_policy = self.opt_dedup_policy.get() if hasattr(self, "opt_dedup_policy") else "warn"
        sort_regs = (
            bool(self.var_sort_registers.get()) if hasattr(self, "var_sort_registers") else False
        )
        canon_units = (
            bool(self.var_canonicalize_units.get())
            if hasattr(self, "var_canonicalize_units")
            else True
        )
        emit_ini = (
            bool(self.var_emit_classic_ini.get())
            if hasattr(self, "var_emit_classic_ini")
            else False
        )
        verify_loopback = (
            bool(self.var_verify_loopback.get()) if hasattr(self, "var_verify_loopback") else False
        )
        enable_ocr = bool(self.var_enable_ocr.get()) if hasattr(self, "var_enable_ocr") else False
        export_targets = self._selected_export_targets()

        return CompileOptions(
            manufacturer=mfg,
            model=model,
            protocol=protocol,
            category=category,
            address_offset=offset,
            address_convention=addr_conv,
            byte_order=byte_order,
            sort_registers=sort_regs,
            deduplicate_policy=dedup_policy,
            canonicalize_units=canon_units,
            strict_validation=True,
            sheet_name=sheet_name,
            enable_ocr=enable_ocr,
            emit_classic_ini=emit_ini,
            verify_loopback=verify_loopback,
            export_targets=export_targets,
        )

    def _start_conversion_thread(self) -> threading.Thread | None:
        """Launches DefinitionCompiler conversion in a background thread."""
        if self.is_processing:
            return None

        input_path = self.entry_input_file.get().strip().strip("\"'")
        if not input_path:
            messagebox.showwarning("Missing file", "Please select a source file.")
            return None

        if not os.path.exists(input_path):
            messagebox.showerror("Error", f"The source file does not exist:\n{input_path}")
            return None

        mfg = self.entry_mfg.get().strip() or "Manufacturer"
        model = self.entry_model.get().strip() or "Model"
        protocol = self.opt_protocol.get() if hasattr(self, "opt_protocol") else "Modbus"
        category = self.opt_category.get() if hasattr(self, "opt_category") else "Inverter"

        sheet_param: str | None = None
        if hasattr(self, "opt_sheet"):
            sheet_val = self.opt_sheet.get()
            if sheet_val and not sheet_val.startswith(("📄", "⏳")):
                sheet_param = sheet_val.replace("📑 ", "").strip()

        try:
            offset = int(self.entry_offset.get().strip() or "0")
        except ValueError:
            messagebox.showerror("Invalid offset", "The address offset must be an integer.")
            return None

        try:
            compile_opts = self._build_compile_options(
                mfg=mfg,
                model=model,
                protocol=protocol,
                category=category,
                offset=offset,
                sheet_name=sheet_param,
            )
        except ValueError as exc:
            messagebox.showerror("Invalid Compiler Option", str(exc))
            return None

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
            return None

        if compile_opts.emit_classic_ini:
            ini_path = str(Path(output_path).with_suffix(".ini"))
            if paths_refer_to_same_file(input_path, ini_path):
                messagebox.showerror(
                    "Invalid output file",
                    "The companion INI output path must differ from the source document.",
                )
                return None

        if os.path.exists(output_path) and not messagebox.askyesno(
            "Overwrite output file",
            f"The output file already exists:\n{output_path}\n\nReplace it?",
        ):
            return None

        self._compile_token += 1
        token = self._compile_token
        self.is_processing = True
        self.btn_convert.configure(state="disabled")
        if hasattr(self, "btn_reset"):
            self.btn_reset.configure(state="disabled")
        if hasattr(self, "progress_bar"):
            self.progress_bar.start()
        status_msg = "Processing... Extracting & compiling Modbus tables..."
        if compile_opts.verify_loopback:
            status_msg = "Processing... Compiling & running VirtualModbusServer loopback..."
        self.lbl_results_badge.configure(text=status_msg)

        for item in self.tree_preview.get_children():
            self.tree_preview.delete(item)

        thread = threading.Thread(
            target=self._run_conversion_worker,
            args=(
                input_path,
                output_path,
                mfg,
                model,
                protocol,
                category,
                offset,
                sheet_param,
                compile_opts,
                token,
            ),
            daemon=True,
        )
        thread.start()
        return thread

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
        compile_options: CompileOptions | None = None,
        token: int | None = None,
    ) -> None:
        """Background worker executing DefinitionCompiler + optional loopback verification."""
        import DefFileGenerator.def_gen as _def_gen

        ext = os.path.splitext(input_path)[1].lower()
        try:
            if paths_refer_to_same_file(input_path, output_path):
                raise ValueError("The output file must differ from the source document.")
            if ext not in SUPPORTED_EXTRACT_EXTENSIONS:
                supported = ", ".join(sorted(SUPPORTED_EXTRACT_EXTENSIONS))
                raise ValueError(f"Unsupported format: {ext}. Supported: {supported}")

            opts = (
                compile_options
                if compile_options is not None
                else CompileOptions(
                    manufacturer=mfg,
                    model=model,
                    protocol=protocol,
                    category=category,
                    address_offset=offset,
                    strict_validation=True,
                    sheet_name=sheet_name,
                )
            )
            output_ini = Path(output_path).with_suffix(".ini") if opts.emit_classic_ini else None
            export_dir = Path(output_path).parent if opts.export_targets else None

            logger.info(
                "Starting DefinitionCompiler extraction from: %s (sheet=%s, conv=%s, byte_order=%s, loopback=%s)",
                input_path,
                opts.sheet_name,
                opts.address_convention,
                opts.byte_order or "native",
                opts.verify_loopback,
            )

            gui_mod = sys.modules.get("DefFileGenerator.gui")
            gui_run_gen = getattr(gui_mod, "run_generator", None) if gui_mod is not None else None
            patch_ctx: Any = (
                patch.object(_def_gen, "run_generator", gui_run_gen)
                if (gui_run_gen is not None and gui_run_gen is not _def_gen.run_generator)
                else contextlib.nullcontext()
            )
            with patch_ctx:
                result = DefinitionCompiler().compile_file(
                    input_path,
                    opts,
                    output_csv=output_path,
                    output_ini=output_ini,
                    export_dir=export_dir,
                    overwrite=True,
                )

            if not result.is_valid:
                raise RuntimeError("The generated definition failed strict validation.")
            if result.loopback is not None and not result.loopback.get("passed", False):
                mismatches = result.loopback.get("mismatches") or []
                preview_mismatch = "; ".join(str(m) for m in mismatches[:5])
                raise RuntimeError(
                    f"VirtualModbusServer loopback verification failed: {preview_mismatch or 'mismatch detected'}"
                )
            for target_name, target_res in result.exported_targets.items():
                if not target_res.success:
                    raise RuntimeError(f"Export target '{target_name}' failed.")

            preview_rows = definition_preview(result.csv_content, limit=1000)

            if not self._closing and (token is None or token == self._compile_token):
                if token is None:
                    self._enqueue_ui_call(
                        self._on_conversion_success,
                        output_path,
                        preview_rows,
                        result.validation,
                        result,
                    )
                else:
                    self._enqueue_ui_call(
                        self._on_conversion_success,
                        output_path,
                        preview_rows,
                        result.validation,
                        result,
                        token,
                    )

        except Exception as exc:
            logger.exception("Conversion failed")
            if not self._closing and (token is None or token == self._compile_token):
                if token is None:
                    self._enqueue_ui_call(self._on_conversion_error, str(exc))
                else:
                    self._enqueue_ui_call(self._on_conversion_error, str(exc), token)

    def _on_conversion_success(
        self,
        output_path: str,
        mapped_rows: list[dict[str, Any]],
        report: ValidationReport,
        compile_result: CompileResult | None = None,
        token: int | None = None,
    ) -> None:
        if self._closing or (token is not None and token != self._compile_token):
            return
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
            self.last_compile_result = compile_result
            self.last_generated_ini = (
                str(compile_result.output_ini)
                if compile_result is not None and compile_result.output_ini is not None
                else None
            )

            self.btn_open_file.configure(state="normal")
            self.btn_open_folder.configure(state="normal")
            self.btn_copy_csv.configure(state="normal")
            if hasattr(self, "btn_wiring_preview"):
                self.btn_wiring_preview.configure(
                    state="normal" if os.path.isfile(output_path) else "disabled"
                )

            self.extracted_rows = list(mapped_rows)
            self.current_preview_rows = list(mapped_rows)

            scorecard: QualityScorecard | None = (
                compile_result.scorecard if compile_result is not None else None
            )
            if scorecard is None and os.path.isfile(output_path):
                with contextlib.suppress(OSError):
                    csv_text = Path(output_path).read_text(encoding="utf-8-sig")
                    scorecard = compute_quality_scorecard(csv_text, report)
            self.last_scorecard = scorecard

            if hasattr(self, "lbl_scorecard_headline") and hasattr(self, "lbl_scorecard_dims"):
                update_scorecard_banner(
                    self.lbl_scorecard_headline,
                    self.lbl_scorecard_dims,
                    scorecard,
                    use_ctk=is_customtkinter_enabled(self, HAS_CUSTOMTKINTER),
                    ini_stats=compile_result.ini_stats if compile_result is not None else None,
                    loopback=compile_result.loopback if compile_result is not None else None,
                )

            count = report.register_count
            extra_parts: list[str] = []
            if scorecard is not None:
                extra_parts.append(f"Score {scorecard.score}/100 ({scorecard.grade})")
            if compile_result is not None and compile_result.output_ini is not None:
                extra_parts.append(f"INI: {compile_result.output_ini.name}")
            if compile_result is not None and compile_result.loopback is not None:
                lb_ok = bool(compile_result.loopback.get("passed"))
                extra_parts.append("Loopback PASS" if lb_ok else "Loopback FAIL")
            if compile_result is not None and compile_result.exported_targets:
                extra_parts.append(f"Targets: {', '.join(sorted(compile_result.exported_targets))}")
            extra_suffix = f" · {' · '.join(extra_parts)}" if extra_parts else ""

            status_text = (
                f"✅ Success: {count:,} registers generated · 100% Valid WebdynSunPM File{extra_suffix}"
                if report.is_valid
                else f"⚠️ Partial success: {count:,} registers generated · {len(report.issues)} issue(s){extra_suffix}"
            )
            self.lbl_results_badge.configure(text=status_text)

            self.entry_search.delete(0, tk.END)
            self._populate_preview_table(self.current_preview_rows)

            info_lines = [
                f"The WebdynSunPM definition file was successfully generated:\n\n{output_path}",
                f"\nGenerated registers: {count:,}",
                f"Validation status: {'VALID' if report.is_valid else 'WARNING'}",
            ]
            if scorecard is not None:
                info_lines.append(f"Quality Scorecard: {scorecard.score}/100 ({scorecard.grade})")
            if compile_result is not None and compile_result.output_ini is not None:
                info_lines.append(f"Companion Classic INI: {compile_result.output_ini}")
            if compile_result is not None and compile_result.loopback is not None:
                lb = compile_result.loopback
                info_lines.append(
                    f"Loopback Verification: {'PASS' if lb.get('passed') else 'FAIL'} "
                    f"({lb.get('csv_signals_verified', 0)} CSV / {lb.get('ini_signals_verified', 0)} INI)"
                )

            messagebox.showinfo("Generation Successful", "\n".join(info_lines))
        except Exception as exc:
            logger.exception("Error updating display")
            messagebox.showerror(
                "Display Error",
                f"Error displaying results in interface:\n{exc}",
            )

    def _on_conversion_error(self, error_msg: str, token: int | None = None) -> None:
        if self._closing or (token is not None and token != self._compile_token):
            return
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
        if "No register could be mapped" in error_msg or "No valid registers mapped" in error_msg:
            guidance = (
                "\n\n💡 Helpful Tips:\n"
                "• For Excel workbooks with multiple tabs, try selecting a specific sheet from the 'Worksheet' dropdown.\n"
                "• Check that the source document contains Modbus register tables and not just brochures.\n"
                "• Detailed diagnostic logs are available in the 'Console & Logs' tab."
            )
        elif "No usable data table" in error_msg or "No register tables extracted" in error_msg:
            guidance = (
                "\n\n💡 Helpful Tips:\n"
                "• Ensure this PDF contains selectable text (not scanned raster images).\n"
                "• If scanned, enable the 'Enable OCR' checkbox before processing.\n"
                "• Check the 'Console & Logs' tab for step-by-step extraction logs."
            )
        messagebox.showerror(
            "Extraction Error", f"Unable to extract registers:\n\n{error_msg}{guidance}"
        )
