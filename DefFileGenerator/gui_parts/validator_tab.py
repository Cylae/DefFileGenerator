#!/usr/bin/env python3
"""Validator & Auditor tab UI builder and background validation handlers."""

from __future__ import annotations

import json
import logging
import os
import threading
import tkinter as tk
from dataclasses import asdict
from tkinter import filedialog, messagebox, ttk
from typing import TYPE_CHECKING, Any

from DefFileGenerator.def_gen import Generator, ValidationReport
from DefFileGenerator.io_utils import staged_text_output

from .metadata import is_customtkinter_enabled

logger = logging.getLogger("DefFileGenerator.gui")

HAS_CUSTOMTKINTER = False
ctk: Any = None
try:
    import customtkinter as _ctk

    ctk = _ctk
    HAS_CUSTOMTKINTER = True
except ImportError:
    pass


class ValidatorTabMixin:
    """Mixin providing the 5-Pillar Validator & Auditor tab."""

    if TYPE_CHECKING:
        _validation_token: int
        last_validation_report: ValidationReport | None

    def __getattr__(self, name: str) -> Any:
        raise AttributeError(name)

    def _build_validator_tab(self) -> None:
        parent = self.tab_validator
        use_ctk = is_customtkinter_enabled(self, HAS_CUSTOMTKINTER)

        # File selection
        val_frame = (
            ctk.CTkFrame(parent, corner_radius=8)
            if use_ctk
            else ttk.LabelFrame(parent, text="Definition File to Validate")
        )
        val_frame.pack(fill="x", padx=12, pady=10)

        if use_ctk:
            ctk.CTkLabel(
                val_frame,
                text="Select a WebdynSunPM definition file (.csv):",
                font=ctk.CTkFont(weight="bold"),
            ).pack(anchor="w", padx=14, pady=(10, 2))

            box = ctk.CTkFrame(val_frame, fg_color="transparent")
            box.pack(fill="x", padx=14, pady=(0, 10))

            self.entry_val_file = ctk.CTkEntry(
                box, placeholder_text="Path to the .csv file...", width=600
            )
            self.entry_val_file.pack(side="left", fill="x", expand=True, padx=(0, 10))

            btn_browse_val = ctk.CTkButton(
                box, text="📂 Browse...", width=120, command=self._browse_validator_file
            )
            btn_browse_val.pack(side="left", padx=(0, 8))

            self.btn_run_val = ctk.CTkButton(
                box,
                text="🛡️ Validate Now",
                width=160,
                font=ctk.CTkFont(weight="bold"),
                command=self._start_validation_thread,
            )
            self.btn_run_val.pack(side="left")
        else:
            ttk.Label(
                val_frame,
                text="Select a WebdynSunPM definition file (.csv):",
                font=("Segoe UI", 9, "bold"),
            ).pack(anchor="w", padx=10, pady=(8, 2))

            box = ttk.Frame(val_frame)
            box.pack(fill="x", padx=10, pady=(0, 10))

            self.entry_val_file = ttk.Entry(box, width=70)
            self.entry_val_file.pack(side="left", fill="x", expand=True, padx=(0, 8))

            btn_browse_val = ttk.Button(
                box, text="📂 Browse...", command=self._browse_validator_file
            )
            btn_browse_val.pack(side="left", padx=(0, 6))

            self.btn_run_val = ttk.Button(
                box,
                text="🛡️ Validate Now",
                command=self._start_validation_thread,
            )
            self.btn_run_val.pack(side="left")

        # Summary Banner
        self.banner_frame = ctk.CTkFrame(parent, corner_radius=8) if use_ctk else ttk.Frame(parent)
        self.banner_frame.pack(fill="x", padx=12, pady=(0, 8))

        if use_ctk:
            self.lbl_val_status: Any = ctk.CTkLabel(
                self.banner_frame,
                text="No file validated. Select a WebdynSunPM definition above.",
                font=ctk.CTkFont(size=13, weight="bold"),
            )
            self.lbl_val_status.pack(side="left", padx=16, pady=10)

            self.btn_export_val = ctk.CTkButton(
                self.banner_frame,
                text="💾 Export Report",
                width=140,
                state="disabled",
                command=self._export_validation_report,
            )
            self.btn_export_val.pack(side="right", padx=14, pady=10)
        else:
            self.lbl_val_status = ttk.Label(
                self.banner_frame,
                text="No file validated. Select a WebdynSunPM definition above.",
                font=("Segoe UI", 10, "bold"),
            )
            self.lbl_val_status.pack(side="left", padx=12, pady=8)

            self.btn_export_val = ttk.Button(
                self.banner_frame,
                text="💾 Export Report",
                state="disabled",
                command=self._export_validation_report,
            )
            self.btn_export_val.pack(side="right", padx=12, pady=8)

        # Issues Table
        table_frame = ttk.Frame(parent)
        table_frame.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        columns = ("line", "severity", "code", "field", "message")
        self.tree_issues = ttk.Treeview(
            table_frame, columns=columns, show="headings", selectmode="browse"
        )

        headers = [
            ("Line", 65),
            ("Severity", 90),
            ("Code", 130),
            ("Field", 100),
            ("Message / Error Description", 550),
        ]
        for col, (name, width) in zip(columns, headers, strict=False):
            self.tree_issues.heading(col, text=name)
            self.tree_issues.column(col, width=width, anchor="w" if col == "message" else "center")

        scrollbar_val = ttk.Scrollbar(
            table_frame, orient="vertical", command=self.tree_issues.yview
        )
        self.tree_issues.configure(yscrollcommand=scrollbar_val.set)
        scrollbar_val.pack(side="right", fill="y")
        self.tree_issues.pack(fill="both", expand=True)

    def _browse_validator_file(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Select a WebdynSunPM definition",
            filetypes=[("CSV Definition File", "*.csv"), ("All files", "*.*")],
        )
        if file_path:
            self.entry_val_file.delete(0, tk.END)
            self.entry_val_file.insert(0, file_path)
            self._start_validation_thread()

    def _start_validation_thread(self) -> threading.Thread | None:
        """Runs CSV validation in a background daemon thread without blocking the UI loop."""
        if getattr(self, "_is_validating", False):
            return None
        filepath = self.entry_val_file.get().strip().strip("\"'")
        if not filepath or not os.path.exists(filepath):
            messagebox.showwarning("File not found", "Please select an existing CSV file.")
            return None

        self._validation_token += 1
        token = self._validation_token
        self._is_validating = True
        self.btn_export_val.configure(state="disabled")
        if is_customtkinter_enabled(self, HAS_CUSTOMTKINTER):
            self.lbl_val_status.configure(
                text="⏳ Validating definition file...",
                text_color="#38BDF8",
            )
        else:
            self.lbl_val_status.configure(text="⏳ Validating definition file...")

        thread = threading.Thread(
            target=self._run_validation_worker,
            args=(filepath, token),
            daemon=True,
        )
        thread.start()
        return thread

    def _run_validation_worker(self, filepath: str, token: int) -> None:
        """Background worker for strict WebdynSunPM CSV validation."""
        generator = Generator()
        try:
            report = generator.validate_csv_detailed(filepath, strict=True)
        except Exception as exc:
            logger.exception("Validation error for %s", filepath)
            if not self._closing and token == self._validation_token:
                self._enqueue_ui_call(self._on_validation_error, token, filepath, str(exc))
            return

        if not self._closing and token == self._validation_token:
            self._enqueue_ui_call(self._on_validation_success, token, report)

    def _on_validation_success(self, token: int, report: ValidationReport) -> None:
        if self._closing or token != self._validation_token:
            return
        self._is_validating = False
        self._apply_validation_report(report)

    def _on_validation_error(self, token: int, filepath: str, error_msg: str) -> None:
        if self._closing or token != self._validation_token:
            return
        self._is_validating = False
        status_text = f"❌ Validation error for {os.path.basename(filepath)}"
        if is_customtkinter_enabled(self, HAS_CUSTOMTKINTER):
            self.lbl_val_status.configure(text=status_text, text_color="#EF4444")
        else:
            self.lbl_val_status.configure(text=status_text)
        messagebox.showerror("Validation Error", f"Could not validate file:\n{error_msg}")

    def _run_validation(self) -> None:
        """Synchronous CSV validation entrypoint preserved for direct scripting and tests."""
        filepath = self.entry_val_file.get().strip().strip("\"'")
        if not filepath or not os.path.exists(filepath):
            messagebox.showwarning("File not found", "Please select an existing CSV file.")
            return

        self._validation_token += 1
        generator = Generator()
        try:
            report = generator.validate_csv_detailed(filepath, strict=True)
        except Exception as exc:
            logger.exception("Validation error for %s", filepath)
            messagebox.showerror("Validation Error", f"Could not validate file:\n{exc}")
            return
        self._is_validating = False
        self._apply_validation_report(report)

    def _apply_validation_report(self, report: ValidationReport) -> None:
        """Populates the validator banner and issues table on the Tk main thread."""
        self.last_validation_report = report

        # Clear existing table
        for item in self.tree_issues.get_children():
            self.tree_issues.delete(item)

        use_ctk = is_customtkinter_enabled(self, HAS_CUSTOMTKINTER)
        # Update status banner
        if report.is_valid:
            status_text = (
                f"✅ 100% COMPLIANT DEFINITION · {report.register_count} valid registers · 0 errors"
            )
            if use_ctk:
                self.lbl_val_status.configure(
                    text=status_text,
                    text_color="#10B981",  # Emerald green
                )
            else:
                self.lbl_val_status.configure(text=status_text)
        else:
            errs = report.stats.get("errors", 0)
            warns = report.stats.get("warnings", 0)
            status_text = f"❌ NON-COMPLIANT DEFINITION · {report.register_count} registers · {errs} Critical Error(s) · {warns} Warning(s)"
            if use_ctk:
                self.lbl_val_status.configure(
                    text=status_text,
                    text_color="#EF4444",  # Crimson red
                )
            else:
                self.lbl_val_status.configure(text=status_text)

        self.btn_export_val.configure(state="normal")

        # Insert issues into tree
        if not report.issues:
            self.tree_issues.insert(
                "",
                "end",
                values=(
                    "-",
                    "INFO",
                    "CLEAN",
                    "-",
                    "No problems detected. The file complies with the Webdyn specification.",
                ),
            )
        else:
            for issue in report.issues:
                self.tree_issues.insert(
                    "",
                    "end",
                    values=(
                        issue.line if issue.line > 0 else "-",
                        issue.severity,
                        issue.code,
                        issue.field,
                        issue.message,
                    ),
                )

    def _export_validation_report(self) -> None:
        if not self.last_validation_report:
            return
        out_path = filedialog.asksaveasfilename(
            title="Export validation report",
            defaultextension=".txt",
            filetypes=[("Text File", "*.txt"), ("JSON File", "*.json")],
        )
        if not out_path:
            return

        report = self.last_validation_report
        try:
            if os.path.splitext(out_path)[1].lower() == ".json":
                with staged_text_output(out_path) as f:
                    json.dump(asdict(report), f, ensure_ascii=False, indent=2)
                    f.write("\n")
                messagebox.showinfo("Export successful", f"Validation report saved as:\n{out_path}")
                return
            with staged_text_output(out_path) as f:
                f.write("=" * 70 + "\n")
                f.write("WEBDYNSUNPM AUDIT AND VALIDATION REPORT\n")
                f.write("=" * 70 + "\n\n")
                f.write(f"Status : {'VALID' if report.is_valid else 'NON-COMPLIANT'}\n")
                f.write(f"Total registers: {report.register_count}\n")
                f.write(f"Errors : {report.stats.get('errors', 0)}\n")
                f.write(f"Warnings: {report.stats.get('warnings', 0)}\n\n")
                f.write("-" * 70 + "\n")
                f.write("DETAILS OF DETECTED ANOMALIES:\n")
                f.write("-" * 70 + "\n")
                for issue in report.issues:
                    f.write(
                        f"[{issue.severity}] Line {issue.line} | Code: {issue.code} | Field: {issue.field}\n"
                        f"       --> {issue.message}\n"
                    )
            messagebox.showinfo("Export successful", f"Validation report saved as:\n{out_path}")
        except OSError as exc:
            messagebox.showerror("Export failed", f"Unable to save validation report:\n{exc}")
