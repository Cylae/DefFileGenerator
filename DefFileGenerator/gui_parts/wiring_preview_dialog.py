#!/usr/bin/env python3
"""Wiring Diagram Preview dialog using wiring_illustrations and Pillow ImageTk."""

from __future__ import annotations

import atexit
import contextlib
import csv
import logging
import queue
import shutil
import tempfile
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

from DefFileGenerator.io_utils import staged_bytes_output
from DefFileGenerator.project_layout import PROJECT_LAYOUT
from DefFileGenerator.wiring_illustrations import (
    VENDOR_NOTES,
    _normalize_key,
)
from DefFileGenerator.wiring_illustrations import (
    render as render_wiring_png,
)
from DefFileGenerator.wiring_illustrations import (
    safe_name as wiring_safe_name,
)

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

Image: Any = None
HAS_IMAGETK = False
ImageTk: Any = None
try:
    from PIL import Image as _Image
    from PIL import ImageTk as _ImageTk

    Image = _Image
    ImageTk = _ImageTk
    HAS_IMAGETK = True
except ImportError:
    pass


def find_existing_wiring_png(
    csv_path: Path,
    *,
    production_root: Path | None = None,
    docs_root: Path | None = None,
) -> Path | None:
    """Locate an existing pre-rendered range wiring PNG under docs/images/ranges/ if present."""
    docs_base = docs_root if docs_root is not None else (PROJECT_LAYOUT.root / "docs")
    ranges_dir = docs_base / "images" / "ranges"
    if not ranges_dir.is_dir():
        return None
    prod_root = production_root if production_root is not None else PROJECT_LAYOUT.production
    try:
        rel = csv_path.resolve().relative_to(prod_root.resolve())
    except (OSError, ValueError):
        rel = Path(csv_path.name)
    candidate = ranges_dir / wiring_safe_name(rel)
    if candidate.is_file():
        return candidate
    return None


def render_wiring_diagram_png(
    csv_path: Path,
    output_png: Path,
    *,
    production_root: Path | None = None,
) -> Path:
    """Render (or reuse cached) wiring diagram PNG for *csv_path* into *output_png*."""
    output_png.parent.mkdir(parents=True, exist_ok=True)
    render_wiring_png(csv_path, output_png, production_root=production_root, reuse_cached=True)
    return output_png


def load_wiring_photo_image(
    png_path: Path,
    master: Any,
    *,
    max_size: tuple[int, int] = (920, 540),
) -> tuple[Any | None, tuple[int, int]]:
    """Load PNG via Pillow and return (ImageTk.PhotoImage | None, (width, height))."""
    with Image.open(png_path) as img:
        orig_size = (img.width, img.height)
        if not HAS_IMAGETK or ImageTk is None or master is None:
            return None, orig_size
        resized = img.copy()
        resized.thumbnail(max_size, Image.Resampling.LANCZOS)
        try:
            photo = ImageTk.PhotoImage(resized, master=master)
            return photo, orig_size
        except (RuntimeError, tk.TclError, OSError) as exc:
            logger.debug("ImageTk.PhotoImage unavailable in current display context: %s", exc)
            return None, orig_size


def extract_wiring_summary(csv_path: Path) -> str:
    """Extract a concise human-readable wiring & commissioning summary from a definition CSV."""
    try:
        with csv_path.open("r", encoding="utf-8-sig", errors="replace", newline="") as handle:
            rows = list(csv.reader(handle, delimiter=";"))
    except OSError as exc:
        return f"Unable to read {csv_path.name}: {exc}"

    header = rows[0] if rows else []
    protocol = header[0].strip() if len(header) > 0 and header[0].strip() else "Modbus"
    category = header[1].strip() if len(header) > 1 and header[1].strip() else "Device"
    manufacturer = header[2].strip() if len(header) > 2 and header[2].strip() else "Unknown"
    model = header[3].strip() if len(header) > 3 and header[3].strip() else csv_path.stem
    reg_count = sum(1 for r in rows[1:] if len(r) >= 4 and r[0].strip().isdigit())
    fcs = sorted(
        {f"FC{int(r[1].strip()):02d}" for r in rows[1:] if len(r) >= 4 and r[1].strip().isdigit()}
    )
    fc_text = ", ".join(fcs) if fcs else "FC03/FC04"
    note = VENDOR_NOTES.get(
        _normalize_key(manufacturer),
        "Verify RS-485 A(+)/B(-) polarity or LAN1 TCP :502 parameters in the vendor manual.",
    )
    return (
        f"{manufacturer} {model} ({category})  ·  Protocol: {protocol}  ·  "
        f"{reg_count} registers ({fc_text})\n"
        f"Commissioning Note: {note}"
    )


class WiringPreviewDialog:
    """Non-blocking wiring diagram preview modal with clean headless/ImageTk fallback."""

    def __init__(
        self,
        parent: Any,
        csv_path: Path,
        *,
        production_root: Path | None = None,
        docs_root: Path | None = None,
        use_ctk: bool | None = None,
    ) -> None:
        self.parent = parent
        self.csv_path = Path(csv_path)
        self.production_root = production_root
        self.docs_root = docs_root
        self._use_ctk = (
            bool(use_ctk)
            if use_ctk is not None
            else is_customtkinter_enabled(parent, HAS_CUSTOMTKINTER)
        )
        self._closing = False
        self._render_token = 0
        self._temp_dir = Path(tempfile.mkdtemp(prefix="dfg_wiring_preview_"))
        atexit.register(shutil.rmtree, self._temp_dir, True)
        self._png_path: Path | None = None
        self._photo_image: Any | None = None
        self._image_size: tuple[int, int] = (0, 0)
        self._ui_queue: queue.Queue[tuple[Any, tuple[Any, ...]]] = queue.Queue(maxsize=32)
        self._poll_after_id: str | None = None
        self.window: Any | None = None
        self.lbl_status: Any | None = None
        self.lbl_image: Any | None = None
        self.lbl_summary: Any | None = None
        self.btn_save: Any | None = None

        self._build_window()
        self.start_render()

    def _build_window(self) -> None:
        summary_text = extract_wiring_summary(self.csv_path)
        use_ctk_local = bool(self._use_ctk and HAS_CUSTOMTKINTER and ctk is not None)
        try:
            self.window = (
                ctk.CTkToplevel(self.parent) if use_ctk_local else tk.Toplevel(self.parent)
            )
            self.window.title(f"Wiring Diagram Preview — {self.csv_path.name}")
            self.window.geometry("980x690")
            self.window.minsize(720, 520)
            if hasattr(self.window, "protocol"):
                self.window.protocol("WM_DELETE_WINDOW", self.close)
            if hasattr(self.window, "bind"):
                self.window.bind("<Destroy>", self._on_destroy, add="+")
        except (RuntimeError, tk.TclError) as exc:
            logger.debug("Toplevel unavailable (%s); using headless preview state", exc)
            self.window = None
            return

        if use_ctk_local:
            top_bar = ctk.CTkFrame(self.window, fg_color="transparent")
            top_bar.pack(fill="x", padx=14, pady=(10, 4))
            self.lbl_status = ctk.CTkLabel(
                top_bar,
                text="⏳ Rendering wiring topology diagram...",
                font=ctk.CTkFont(size=13, weight="bold"),
            )
            self.lbl_status.pack(side="left")
            self.btn_save = ctk.CTkButton(
                top_bar,
                text="💾 Save PNG...",
                width=130,
                state="disabled",
                command=self.save_png_as,
            )
            self.btn_save.pack(side="right", padx=(8, 0))
            ctk.CTkButton(top_bar, text="Close", width=90, command=self.close).pack(side="right")

            self.lbl_image = tk.Label(
                self.window,
                text="Rendering diagram...",
                bg="#0F172A",
                fg="#E2E8F0",
                font=("Segoe UI", 11),
            )
            self.lbl_image.pack(fill="both", expand=True, padx=14, pady=6)

            self.lbl_summary = ctk.CTkLabel(
                self.window,
                text=summary_text,
                justify="left",
                wraplength=920,
                font=ctk.CTkFont(size=12),
            )
            self.lbl_summary.pack(fill="x", padx=14, pady=(4, 12))
        else:
            top_bar = ttk.Frame(self.window)
            top_bar.pack(fill="x", padx=10, pady=(8, 4))
            self.lbl_status = ttk.Label(
                top_bar,
                text="⏳ Rendering wiring topology diagram...",
                font=("Segoe UI", 10, "bold"),
            )
            self.lbl_status.pack(side="left")
            self.btn_save = ttk.Button(
                top_bar,
                text="💾 Save PNG...",
                state="disabled",
                command=self.save_png_as,
            )
            self.btn_save.pack(side="right", padx=(6, 0))
            ttk.Button(top_bar, text="Close", command=self.close).pack(side="right")

            self.lbl_image = tk.Label(
                self.window,
                text="Rendering diagram...",
                bg="#0F172A",
                fg="#E2E8F0",
                font=("Segoe UI", 11),
            )
            self.lbl_image.pack(fill="both", expand=True, padx=10, pady=6)

            self.lbl_summary = ttk.Label(
                self.window,
                text=summary_text,
                justify="left",
                wraplength=920,
                font=("Segoe UI", 9),
            )
            self.lbl_summary.pack(fill="x", padx=10, pady=(4, 10))

        self._schedule_queue_poll()

    def _schedule_queue_poll(self) -> None:
        if self._closing or self.window is None:
            return
        self.drain_queue()
        if not self._closing and hasattr(self.window, "after"):
            with contextlib.suppress(RuntimeError, tk.TclError):
                self._poll_after_id = self.window.after(40, self._schedule_queue_poll)

    def drain_queue(self) -> int:
        """Process queued render callbacks on the UI thread."""
        if self._closing:
            return 0
        count = 0
        try:
            while count < 32 and not self._closing:
                cb, args = self._ui_queue.get_nowait()
                cb(*args)
                count += 1
        except queue.Empty:
            pass
        return count

    def start_render(self) -> threading.Thread:
        """Render or locate the wiring PNG in a background worker thread."""
        self._render_token += 1
        token = self._render_token

        def _worker() -> None:
            try:
                existing = find_existing_wiring_png(
                    self.csv_path,
                    production_root=self.production_root,
                    docs_root=self.docs_root,
                )
                if existing is not None:
                    png_path = existing
                else:
                    target = self._temp_dir / f"{self.csv_path.stem}_wiring.png"
                    png_path = render_wiring_diagram_png(
                        self.csv_path,
                        target,
                        production_root=self.production_root,
                    )
                if not self._closing and token == self._render_token:
                    with contextlib.suppress(queue.Full):
                        self._ui_queue.put_nowait((self._on_render_ready, (token, png_path)))
            except Exception as exc:
                logger.exception("Wiring diagram render failed for %s", self.csv_path)
                if not self._closing and token == self._render_token:
                    with contextlib.suppress(queue.Full):
                        self._ui_queue.put_nowait((self._on_render_error, (token, str(exc))))

        thread = threading.Thread(target=_worker, daemon=True)
        thread.start()
        return thread

    def _on_render_ready(self, token: int, png_path: Path) -> None:
        if self._closing or token != self._render_token:
            return
        self._png_path = png_path
        master = self.window if self.window is not None else self.parent
        photo, img_size = load_wiring_photo_image(png_path, master)
        self._photo_image = photo
        self._image_size = img_size

        if self.btn_save is not None:
            self.btn_save.configure(state="normal")
        if self.lbl_status is not None:
            self.lbl_status.configure(
                text=f"🔌 Wiring Topology Preview ({img_size[0]}x{img_size[1]} px) — {self.csv_path.name}"
            )
        if self.lbl_image is not None:
            if photo is not None:
                self.lbl_image.configure(image=photo, text="")
            else:
                summary = extract_wiring_summary(self.csv_path)
                self.lbl_image.configure(
                    image="",
                    text=(
                        f"Diagram rendered to PNG ({img_size[0]}x{img_size[1]} px):\n"
                        f"{png_path}\n\n"
                        f"(ImageTk display fallback active)\n\n{summary}"
                    ),
                )

    def _on_render_error(self, token: int, error_msg: str) -> None:
        if self._closing or token != self._render_token:
            return
        if self.lbl_status is not None:
            self.lbl_status.configure(text=f"❌ Render failed: {error_msg}")
        if self.lbl_image is not None:
            self.lbl_image.configure(text=f"Could not render wiring diagram:\n{error_msg}")

    def save_png_as(self) -> None:
        """Save the rendered wiring diagram PNG to a user-selected path."""
        if self._png_path is None or not self._png_path.is_file():
            return
        dest = filedialog.asksaveasfilename(
            title="Save Wiring Diagram PNG",
            defaultextension=".png",
            initialfile=f"{self.csv_path.stem}_wiring.png",
            filetypes=[("PNG Image", "*.png")],
        )
        if not dest:
            return
        try:
            data = self._png_path.read_bytes()
            with staged_bytes_output(dest) as stream:
                stream.write(data)
            messagebox.showinfo("Saved", f"Wiring diagram saved to:\n{dest}")
        except OSError as exc:
            messagebox.showerror("Save Error", f"Could not save PNG:\n{exc}")

    def _on_destroy(self, event: Any = None) -> None:
        if event is None or getattr(event, "widget", None) is self.window:
            self._closing = True
            self._render_token += 1
            shutil.rmtree(self._temp_dir, ignore_errors=True)

    def close(self) -> None:
        """Cancel pending callbacks, destroy preview window, and remove temp files."""
        self._closing = True
        self._render_token += 1
        if (
            self._poll_after_id is not None
            and self.window is not None
            and hasattr(self.window, "after_cancel")
        ):
            with contextlib.suppress(Exception):
                self.window.after_cancel(self._poll_after_id)
            self._poll_after_id = None
        if self.window is not None:
            with contextlib.suppress(Exception):
                self.window.destroy()
            self.window = None
        shutil.rmtree(self._temp_dir, ignore_errors=True)
