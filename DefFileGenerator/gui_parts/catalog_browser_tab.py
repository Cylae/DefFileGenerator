#!/usr/bin/env python3
"""Production Catalog Browser tab UI builder and background search/inspection handlers."""

from __future__ import annotations

import contextlib
import logging
import os
import threading
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk
from typing import TYPE_CHECKING, Any, Literal

from DefFileGenerator.catalog_service import CatalogEntry, search_catalog
from DefFileGenerator.core.compiler import QualityScorecard, compute_quality_scorecard
from DefFileGenerator.def_gen import Generator
from DefFileGenerator.project_layout import PROJECT_LAYOUT

from .metadata import is_customtkinter_enabled
from .scorecard_panel import create_scorecard_banner, update_scorecard_banner
from .wiring_preview_dialog import WiringPreviewDialog

logger = logging.getLogger("DefFileGenerator.gui")

HAS_CUSTOMTKINTER = False
ctk: Any = None
try:
    import customtkinter as _ctk

    ctk = _ctk
    HAS_CUSTOMTKINTER = True
except ImportError:
    pass


class CatalogBrowserTabMixin:
    """Mixin providing the Production & Catalog Browser tab with Scorecard & Wiring Preview."""

    if TYPE_CHECKING:
        _closing: bool
        _catalog_token: int
        _catalog_inspect_token: int
        _is_catalog_loading: bool

    def __getattr__(self, name: str) -> Any:
        raise AttributeError(name)

    def _get_catalog_roots(self) -> list[Path]:
        """Return existing catalog directories (production/ and catalog/), never sources/."""
        override = getattr(self, "_catalog_roots", None)
        if override is not None:
            return [Path(p) for p in override if Path(p).is_dir()]
        candidates = (PROJECT_LAYOUT.production, PROJECT_LAYOUT.root / "catalog")
        return [p for p in candidates if p.is_dir()]

    def _build_catalog_tab(self) -> None:
        parent = self.tab_catalog
        use_ctk = is_customtkinter_enabled(self, HAS_CUSTOMTKINTER)
        self._catalog_entry_paths: dict[str, Path] = {}
        self._catalog_entry_map: dict[str, CatalogEntry] = {}
        self._catalog_root_by_iid: dict[str, Path] = {}

        # Search & Filter Bar
        search_bar = (
            ctk.CTkFrame(parent, corner_radius=8)
            if use_ctk
            else ttk.LabelFrame(parent, text="Browse Production & Catalog Definitions")
        )
        search_bar.pack(fill="x", padx=12, pady=(10, 6))

        prefix_choices = ["All", "INV", "MET", "SEN", "BAT", "COM", "OTH"]

        if use_ctk:
            row = ctk.CTkFrame(search_bar, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=10)

            self.entry_cat_search = ctk.CTkEntry(
                row,
                placeholder_text="🔍 Search manufacturer, model, category, or filename...",
                width=440,
            )
            self.entry_cat_search.pack(side="left", fill="x", expand=True, padx=(0, 8))
            self.entry_cat_search.bind("<Return>", lambda _e: self._start_catalog_search_thread())

            self.opt_cat_prefix = ctk.CTkOptionMenu(row, values=prefix_choices, width=95)
            self.opt_cat_prefix.set("All")
            self.opt_cat_prefix.pack(side="left", padx=(0, 8))

            self.btn_cat_search = ctk.CTkButton(
                row,
                text="🔍 Search",
                width=110,
                command=self._start_catalog_search_thread,
            )
            self.btn_cat_search.pack(side="left", padx=(0, 8))

            self.lbl_cat_status = ctk.CTkLabel(
                row,
                text="Click Search to load catalog",
                font=ctk.CTkFont(size=11, weight="bold"),
                text_color="#94A3B8",
            )
            self.lbl_cat_status.pack(side="right")
        else:
            row = ttk.Frame(search_bar)
            row.pack(fill="x", padx=10, pady=8)

            self.entry_cat_search = ttk.Entry(row, width=50)
            self.entry_cat_search.pack(side="left", fill="x", expand=True, padx=(0, 8))
            self.entry_cat_search.bind("<Return>", lambda _e: self._start_catalog_search_thread())

            self.opt_cat_prefix = ttk.Combobox(
                row, values=prefix_choices, state="readonly", width=8
            )
            self.opt_cat_prefix.set("All")
            self.opt_cat_prefix.pack(side="left", padx=(0, 8))

            self.btn_cat_search = ttk.Button(
                row,
                text="🔍 Search",
                command=self._start_catalog_search_thread,
            )
            self.btn_cat_search.pack(side="left", padx=(0, 8))

            self.lbl_cat_status = ttk.Label(
                row,
                text="Click Search to load catalog",
                font=("Segoe UI", 9, "bold"),
            )
            self.lbl_cat_status.pack(side="right")

        # Catalog Table
        table_frame = ttk.Frame(parent)
        table_frame.pack(fill="both", expand=True, padx=12, pady=(0, 6))

        columns = (
            "manufacturer",
            "model",
            "category",
            "prefix",
            "registers",
            "ini",
            "size_kb",
            "path",
        )
        self.tree_catalog = ttk.Treeview(
            table_frame, columns=columns, show="headings", selectmode="browse"
        )
        headers = [
            ("Manufacturer", 140),
            ("Model", 210),
            ("Category", 105),
            ("Prefix", 65),
            ("Regs", 70),
            ("INI", 55),
            ("KB", 65),
            ("Relative Path", 280),
        ]
        for col, (title, width) in zip(columns, headers, strict=False):
            self.tree_catalog.heading(col, text=title)
            anchor: Literal["w", "center"] = (
                "w" if col in {"manufacturer", "model", "path"} else "center"
            )
            self.tree_catalog.column(col, width=width, anchor=anchor)

        scrollbar_y = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree_catalog.yview)
        scrollbar_x = ttk.Scrollbar(
            table_frame, orient="horizontal", command=self.tree_catalog.xview
        )
        self.tree_catalog.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)
        scrollbar_y.pack(side="right", fill="y")
        scrollbar_x.pack(side="bottom", fill="x")
        self.tree_catalog.pack(fill="both", expand=True)
        self.tree_catalog.bind("<<TreeviewSelect>>", self._on_catalog_entry_selected)
        self.tree_catalog.bind("<Double-1>", lambda _e: self._open_selected_catalog_in_validator())

        # Selection Detail + QualityScorecard + Actions
        detail_frame = ctk.CTkFrame(parent, corner_radius=8) if use_ctk else ttk.Frame(parent)
        detail_frame.pack(fill="x", padx=12, pady=(0, 8))

        top_detail = (
            ctk.CTkFrame(detail_frame, fg_color="transparent")
            if use_ctk
            else ttk.Frame(detail_frame)
        )
        top_detail.pack(fill="x", padx=10, pady=(6, 2))

        if use_ctk:
            self.lbl_cat_detail = ctk.CTkLabel(
                top_detail,
                text="Select a definition above to inspect QualityScorecard, validate, or preview wiring.",
                font=ctk.CTkFont(size=12, weight="bold"),
            )
            self.lbl_cat_detail.pack(side="left")

            self.btn_cat_wiring = ctk.CTkButton(
                top_detail,
                text="🔌 Preview Wiring",
                width=140,
                state="disabled",
                command=self._preview_selected_catalog_wiring,
            )
            self.btn_cat_wiring.pack(side="right", padx=(6, 0))

            self.btn_cat_validate = ctk.CTkButton(
                top_detail,
                text="🛡️ Open in Validator",
                width=155,
                state="disabled",
                command=self._open_selected_catalog_in_validator,
            )
            self.btn_cat_validate.pack(side="right", padx=(6, 0))
        else:
            self.lbl_cat_detail = ttk.Label(
                top_detail,
                text="Select a definition above to inspect QualityScorecard, validate, or preview wiring.",
                font=("Segoe UI", 9, "bold"),
            )
            self.lbl_cat_detail.pack(side="left")

            self.btn_cat_wiring = ttk.Button(
                top_detail,
                text="🔌 Preview Wiring",
                state="disabled",
                command=self._preview_selected_catalog_wiring,
            )
            self.btn_cat_wiring.pack(side="right", padx=(6, 0))

            self.btn_cat_validate = ttk.Button(
                top_detail,
                text="🛡️ Open in Validator",
                state="disabled",
                command=self._open_selected_catalog_in_validator,
            )
            self.btn_cat_validate.pack(side="right", padx=(6, 0))

        (
            self.cat_scorecard_frame,
            self.lbl_cat_scorecard_headline,
            self.lbl_cat_scorecard_dims,
        ) = create_scorecard_banner(
            detail_frame,
            use_ctk=use_ctk,
            initial_text="Quality Scorecard: Select an entry to compute score",
        )
        self.cat_scorecard_frame.pack(fill="x", padx=8, pady=(2, 6))

    def _start_catalog_search_thread(self) -> threading.Thread | None:
        """Search production/ and catalog/ off the Tkinter UI thread."""
        if self._closing:
            return None
        query = self.entry_cat_search.get().strip() if hasattr(self, "entry_cat_search") else ""
        prefix_raw = self.opt_cat_prefix.get() if hasattr(self, "opt_cat_prefix") else "All"
        prefix = "" if not prefix_raw or prefix_raw == "All" else prefix_raw

        self._catalog_token += 1
        token = self._catalog_token
        self._is_catalog_loading = True
        if hasattr(self, "lbl_cat_status"):
            self.lbl_cat_status.configure(text="⏳ Searching catalog...")

        roots = self._get_catalog_roots()
        thread = threading.Thread(
            target=self._run_catalog_search_worker,
            args=(roots, query, prefix, token),
            daemon=True,
        )
        thread.start()
        return thread

    def _run_catalog_search_worker(
        self,
        roots: list[Path],
        query: str,
        prefix: str,
        token: int,
    ) -> None:
        """Background worker invoking catalog_service.search_catalog (never scans sources/)."""
        rows: list[tuple[CatalogEntry, Path, Path]] = []
        total_defs = 0
        manufacturers: set[str] = set()
        sources_dir = PROJECT_LAYOUT.sources if PROJECT_LAYOUT.sources.is_dir() else None
        try:
            for root_dir in roots:
                if not root_dir.is_dir():
                    continue
                res = search_catalog(
                    root_dir,
                    sources_dir=sources_dir,
                    query=query,
                    prefix=prefix,
                )
                total_defs += res.total_definitions
                for entry in res.entries:
                    manufacturers.add(entry.manufacturer.casefold())
                    csv_path = (root_dir / entry.relative_path).resolve()
                    rows.append((entry, csv_path, root_dir))
        except Exception as exc:
            logger.exception("Catalog search failed")
            if not self._closing and token == self._catalog_token:
                self._enqueue_ui_call(self._on_catalog_search_error, token, str(exc))
            return

        if not self._closing and token == self._catalog_token:
            self._enqueue_ui_call(
                self._apply_catalog_results, token, rows, total_defs, len(manufacturers)
            )

    def _apply_catalog_results(
        self,
        token: int,
        rows: list[tuple[CatalogEntry, Path, Path]],
        total_defs: int,
        manufacturers_count: int,
    ) -> None:
        if self._closing or token != self._catalog_token:
            return
        self._is_catalog_loading = False
        self._catalog_entry_paths.clear()
        self._catalog_entry_map.clear()
        self._catalog_root_by_iid.clear()

        for item in self.tree_catalog.get_children():
            self.tree_catalog.delete(item)

        for entry, csv_path, root_dir in rows[:1500]:
            iid = self.tree_catalog.insert(
                "",
                "end",
                values=(
                    entry.manufacturer,
                    entry.model,
                    entry.category,
                    entry.prefix,
                    entry.registers,
                    "Yes" if entry.has_ini else "No",
                    f"{entry.size_kb:.1f}",
                    entry.relative_path,
                ),
            )
            self._catalog_entry_paths[iid] = csv_path
            self._catalog_entry_map[iid] = entry
            self._catalog_root_by_iid[iid] = root_dir

        shown = min(len(rows), 1500)
        status_text = (
            f"📚 {shown:,} / {total_defs:,} definitions · {manufacturers_count} manufacturer(s)"
            if len(rows) <= 1500
            else f"📚 Showing 1,500 of {len(rows):,} matches ({total_defs:,} total)"
        )
        if hasattr(self, "lbl_cat_status"):
            self.lbl_cat_status.configure(text=status_text)

    def _on_catalog_search_error(self, token: int, error_msg: str) -> None:
        if self._closing or token != self._catalog_token:
            return
        self._is_catalog_loading = False
        if hasattr(self, "lbl_cat_status"):
            self.lbl_cat_status.configure(text=f"❌ Catalog error: {error_msg}")

    def _selected_catalog_iid(self) -> str | None:
        if not hasattr(self, "tree_catalog"):
            return None
        selection = self.tree_catalog.selection()
        if not selection:
            return None
        return str(selection[0])

    def _on_catalog_entry_selected(self, event: Any = None) -> threading.Thread | None:
        iid = self._selected_catalog_iid()
        if iid is None or iid not in self._catalog_entry_paths:
            return None
        csv_path = self._catalog_entry_paths[iid]
        entry = self._catalog_entry_map[iid]

        if hasattr(self, "btn_cat_validate"):
            self.btn_cat_validate.configure(state="normal")
        if hasattr(self, "btn_cat_wiring"):
            self.btn_cat_wiring.configure(state="normal")
        if hasattr(self, "lbl_cat_detail"):
            ini_tag = " + Classic .ini" if entry.has_ini else ""
            src_tag = f" · Source: {entry.source_documents[0]}" if entry.source_documents else ""
            self.lbl_cat_detail.configure(
                text=f"{entry.manufacturer} {entry.model} ({entry.category}) · {entry.registers} regs{ini_tag}{src_tag}"
            )

        self._catalog_inspect_token += 1
        token = self._catalog_inspect_token

        def _worker() -> None:
            try:
                csv_text = csv_path.read_text(encoding="utf-8-sig", errors="replace")
                report = Generator().validate_csv_detailed(str(csv_path), strict=True)
                scorecard = compute_quality_scorecard(csv_text, report)
            except Exception as exc:
                logger.debug("Catalog entry scorecard failed for %s: %s", csv_path, exc)
                return
            if not self._closing and token == self._catalog_inspect_token:
                self._enqueue_ui_call(self._apply_catalog_scorecard, token, scorecard)

        thread = threading.Thread(target=_worker, daemon=True)
        thread.start()
        return thread

    def _apply_catalog_scorecard(self, token: int, scorecard: QualityScorecard) -> None:
        if self._closing or token != self._catalog_inspect_token:
            return
        if hasattr(self, "lbl_cat_scorecard_headline") and hasattr(self, "lbl_cat_scorecard_dims"):
            update_scorecard_banner(
                self.lbl_cat_scorecard_headline,
                self.lbl_cat_scorecard_dims,
                scorecard,
                use_ctk=is_customtkinter_enabled(self, HAS_CUSTOMTKINTER),
            )

    def _open_selected_catalog_in_validator(self) -> None:
        iid = self._selected_catalog_iid()
        if iid is None or iid not in self._catalog_entry_paths:
            return
        csv_path = self._catalog_entry_paths[iid]
        if not os.path.isfile(csv_path):
            messagebox.showerror("File Not Found", f"Definition file not found:\n{csv_path}")
            return
        self.entry_val_file.delete(0, tk.END)
        self.entry_val_file.insert(0, str(csv_path))
        if hasattr(self, "tabs"):
            with contextlib.suppress(Exception):
                if is_customtkinter_enabled(self, HAS_CUSTOMTKINTER):
                    self.tabs.set("🛡️ Definition Validator")
                else:
                    self.tabs.select(self.tab_validator)
        self._start_validation_thread()

    def _preview_selected_catalog_wiring(self) -> WiringPreviewDialog | None:
        iid = self._selected_catalog_iid()
        if iid is None or iid not in self._catalog_entry_paths:
            return None
        csv_path = self._catalog_entry_paths[iid]
        root_dir = self._catalog_root_by_iid.get(iid)
        return WiringPreviewDialog(
            self.root,
            csv_path,
            production_root=root_dir,
            use_ctk=is_customtkinter_enabled(self, HAS_CUSTOMTKINTER),
        )
