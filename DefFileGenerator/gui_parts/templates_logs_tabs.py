#!/usr/bin/env python3
"""Templates and Real-time Logs tab UI builders and handlers."""

from __future__ import annotations

import contextlib
import csv
import logging
import queue
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import TYPE_CHECKING, Any

from DefFileGenerator.io_utils import staged_text_output

from .metadata import EQUIPMENT_TEMPLATES, is_customtkinter_enabled

logger = logging.getLogger("DefFileGenerator.gui")

HAS_CUSTOMTKINTER = False
ctk: Any = None
try:
    import customtkinter as _ctk

    ctk = _ctk
    HAS_CUSTOMTKINTER = True
except ImportError:
    pass


class TemplatesLogsMixin:
    """Mixin providing the Templates generator tab and Live Logs viewer tab."""

    if TYPE_CHECKING:
        _closing: bool

    def __getattr__(self, name: str) -> Any:
        raise AttributeError(name)

    def _build_templates_tab(self) -> None:
        parent = self.tab_templates
        use_ctk = is_customtkinter_enabled(self, HAS_CUSTOMTKINTER)

        card = (
            ctk.CTkFrame(parent, corner_radius=8)
            if use_ctk
            else ttk.LabelFrame(parent, text="WebdynSunPM Template Generator")
        )
        card.pack(fill="x", padx=14, pady=12)

        if use_ctk:
            ctk.CTkLabel(
                card,
                text="Pre-structured Solar & Energy Equipment Templates",
                font=ctk.CTkFont(size=14, weight="bold"),
            ).pack(anchor="w", padx=16, pady=(12, 4))

            ctk.CTkLabel(
                card,
                text="Instantly generate compliant, ready-to-use WebdynSunPM definitions :",
            ).pack(anchor="w", padx=16, pady=(0, 10))

            form_grid = ctk.CTkFrame(card, fg_color="transparent")
            form_grid.pack(fill="x", padx=16, pady=(0, 12))

            ctk.CTkLabel(form_grid, text="Equipment Type :", font=ctk.CTkFont(weight="bold")).grid(
                row=0, column=0, sticky="w", padx=(0, 10), pady=6
            )
            self.opt_tmpl_category = ctk.CTkOptionMenu(
                form_grid,
                values=list(EQUIPMENT_TEMPLATES.keys()),
                command=self._on_template_selected,
            )
            self.opt_tmpl_category.set("Inverter")
            self.opt_tmpl_category.grid(row=0, column=1, sticky="w", pady=6)

            self.lbl_tmpl_desc = ctk.CTkLabel(
                form_grid,
                text=EQUIPMENT_TEMPLATES["Inverter"]["description"],
                text_color="#94A3B8",
            )
            self.lbl_tmpl_desc.grid(row=0, column=2, sticky="w", padx=(14, 0), pady=6)

            btn_gen_tmpl = ctk.CTkButton(
                card,
                text="📋 Generate and Save CSV Template",
                font=ctk.CTkFont(weight="bold"),
                height=36,
                command=self._generate_template_action,
            )
            btn_gen_tmpl.pack(anchor="w", padx=16, pady=(4, 14))
        else:
            ttk.Label(
                card,
                text="Pre-structured Solar & Energy Equipment Templates",
                font=("Segoe UI", 11, "bold"),
            ).pack(anchor="w", padx=12, pady=(10, 4))

            ttk.Label(
                card,
                text="Instantly generate compliant, ready-to-use WebdynSunPM definitions :",
            ).pack(anchor="w", padx=12, pady=(0, 8))

            form_grid = ttk.Frame(card)
            form_grid.pack(fill="x", padx=12, pady=(0, 10))

            ttk.Label(form_grid, text="Equipment Type :", font=("Segoe UI", 9, "bold")).grid(
                row=0, column=0, sticky="w", padx=(0, 8), pady=6
            )
            self.opt_tmpl_category = ttk.Combobox(
                form_grid, values=list(EQUIPMENT_TEMPLATES.keys()), state="readonly"
            )
            self.opt_tmpl_category.set("Inverter")
            self.opt_tmpl_category.grid(row=0, column=1, sticky="w", pady=6)
            self.opt_tmpl_category.bind(
                "<<ComboboxSelected>>",
                lambda _e: self._on_template_selected(self.opt_tmpl_category.get()),
            )

            self.lbl_tmpl_desc = ttk.Label(
                form_grid,
                text=EQUIPMENT_TEMPLATES["Inverter"]["description"],
            )
            self.lbl_tmpl_desc.grid(row=0, column=2, sticky="w", padx=(12, 0), pady=6)

            btn_gen_tmpl = ttk.Button(
                card,
                text="📋 Generate and Save CSV Template",
                command=self._generate_template_action,
            )
            btn_gen_tmpl.pack(anchor="w", padx=12, pady=(4, 12))

    def _on_template_selected(self, choice: str) -> None:
        if choice in EQUIPMENT_TEMPLATES:
            self.lbl_tmpl_desc.configure(text=EQUIPMENT_TEMPLATES[choice]["description"])

    def _generate_template_action(self) -> None:
        category = (
            self.opt_tmpl_category.get() if hasattr(self, "opt_tmpl_category") else "Inverter"
        )
        tmpl_data = EQUIPMENT_TEMPLATES.get(category, EQUIPMENT_TEMPLATES["Inverter"])

        prefix = {
            "Inverter": "INV",
            "Meter": "MET",
            "Sensor": "SEN",
            "Battery": "BAT",
            "WeatherStation": "SEN",
            "Generic": "OTH",
        }.get(category, "OTH")
        save_path = filedialog.asksaveasfilename(
            title=f"Save template {category}",
            defaultextension=".csv",
            initialfile=f"{prefix}_Example_{category}.csv",
            filetypes=[("WebdynSunPM CSV Definition File", "*.csv")],
        )
        if not save_path:
            return

        try:
            with staged_text_output(save_path, encoding="utf-8") as f:
                writer = csv.writer(f, delimiter=";", lineterminator="\r\n")
                # Header row
                header_row = ["Modbus", category, f"Example_{category}", "Model_1", ""] + [""] * 6
                writer.writerow(header_row)
                # Register rows
                for r in tmpl_data["registers"]:
                    writer.writerow(r)
        except OSError as exc:
            messagebox.showerror("Save Error", f"Could not write template file:\n{exc}")
            return

        messagebox.showinfo(
            "Generated Template",
            f"The template for '{category}' was created successfully:\n\n{save_path}\n\n"
            f"{len(tmpl_data['registers'])} standard registers configured.",
        )

    # -------------------------------------------------------------------------
    # TAB 4: REAL-TIME LOGS
    # -------------------------------------------------------------------------
    def _build_logs_tab(self) -> None:
        parent = self.tab_logs
        use_ctk = is_customtkinter_enabled(self, HAS_CUSTOMTKINTER)

        btn_bar = ctk.CTkFrame(parent, fg_color="transparent") if use_ctk else ttk.Frame(parent)
        btn_bar.pack(fill="x", padx=12, pady=6)

        if use_ctk:
            btn_clear = ctk.CTkButton(
                btn_bar, text="🗑️ Clear logs", width=120, command=self._clear_logs
            )
            btn_clear.pack(side="left", padx=(0, 8))

            btn_copy = ctk.CTkButton(
                btn_bar, text="📋 Copy logs", width=120, command=self._copy_logs
            )
            btn_copy.pack(side="left")
        else:
            btn_clear = ttk.Button(btn_bar, text="🗑️ Clear logs", command=self._clear_logs)
            btn_clear.pack(side="left", padx=(0, 8))

            btn_copy = ttk.Button(btn_bar, text="📋 Copy logs", command=self._copy_logs)
            btn_copy.pack(side="left")

        # Scrolled text widget for console
        if use_ctk:
            self.txt_logs = ctk.CTkTextbox(parent, font=ctk.CTkFont(family="Consolas", size=11))
            self.txt_logs.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        else:
            self.txt_logs = tk.Text(parent, font=("Consolas", 10), bg="#0F172A", fg="#F8FAFC")
            self.txt_logs.pack(fill="both", expand=True, padx=10, pady=10)

    def _start_log_consumer(self) -> None:
        """Consumes bounded batches of queue messages on the main UI thread via after()."""
        if self._closing:
            return
        try:
            if hasattr(self.root, "winfo_exists") and not self.root.winfo_exists():
                self._closing = True
                return
        except tk.TclError:
            self._closing = True
            return

        self._drain_ui_queue()

        drained = 0
        try:
            while drained < 200:
                level, msg = self.log_queue.get_nowait()
                self._append_log_message(level, msg)
                drained += 1
        except queue.Empty:
            pass
        if not self._closing:
            with contextlib.suppress(RuntimeError, tk.TclError):
                self._log_after_id = self.root.after(50, self._start_log_consumer)

    def _append_log_message(self, level: str, msg: str) -> None:
        prefix = "🔵 " if level == "INFO" else ("🟠 " if level == "WARNING" else "🔴 ")
        formatted = f"{prefix}{msg}\n"
        if is_customtkinter_enabled(self, HAS_CUSTOMTKINTER):
            self.txt_logs.insert("end", formatted)
            with contextlib.suppress(AttributeError, ValueError, TypeError, tk.TclError):
                line_count = int(self.txt_logs.index("end-1c").split(".")[0])
                if line_count > 2000:
                    self.txt_logs.delete("1.0", f"{line_count - 2000}.0")
            self.txt_logs.see("end")
        else:
            self.txt_logs.insert(tk.END, formatted)
            with contextlib.suppress(AttributeError, ValueError, TypeError, tk.TclError):
                line_count = int(self.txt_logs.index("end-1c").split(".")[0])
                if line_count > 2000:
                    self.txt_logs.delete("1.0", f"{line_count - 2000}.0")
            self.txt_logs.see(tk.END)

    def _clear_logs(self) -> None:
        if is_customtkinter_enabled(self, HAS_CUSTOMTKINTER):
            self.txt_logs.delete("1.0", "end")
        else:
            self.txt_logs.delete("1.0", tk.END)

    def _copy_logs(self) -> None:
        if is_customtkinter_enabled(self, HAS_CUSTOMTKINTER):
            logs = self.txt_logs.get("1.0", "end")
        else:
            logs = self.txt_logs.get("1.0", tk.END)
        self.root.clipboard_clear()
        self.root.clipboard_append(logs)
        messagebox.showinfo("Copied", "All logs have been copied to the clipboard.")
