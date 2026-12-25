#!/usr/bin/env python3
"""Reusable QualityScorecard formatting and UI summary banner helpers."""

from __future__ import annotations

from tkinter import ttk
from typing import Any

from DefFileGenerator.core.compiler import QualityScorecard

HAS_CUSTOMTKINTER = False
ctk: Any = None
try:
    import customtkinter as _ctk

    ctk = _ctk
    HAS_CUSTOMTKINTER = True
except ImportError:
    pass


def scorecard_grade_color(grade: str) -> str:
    """Return an accessible status color hex string for a QualityScorecard grade."""
    g = grade.strip().upper()
    if g in {"A+", "A"}:
        return "#10B981"
    if g == "B":
        return "#38BDF8"
    if g == "C":
        return "#F59E0B"
    return "#EF4444"


def format_scorecard_headline(
    scorecard: QualityScorecard,
    *,
    ini_stats: dict[str, Any] | None = None,
    loopback: dict[str, Any] | None = None,
) -> str:
    """Format a concise one-line QualityScorecard summary with INI and loopback status."""
    parts = [f"Quality: {scorecard.score}/100 ({scorecard.grade})"]
    metrics = scorecard.metrics
    tag_cov = metrics.get("tag_coverage_pct")
    if isinstance(tag_cov, (int, float)):
        parts.append(f"Tags: {tag_cov:.0f}%")

    if ini_stats:
        eff = ini_stats.get("packing_efficiency_pct")
        req_count = ini_stats.get("request_count") or ini_stats.get("requests")
        var_count = ini_stats.get("variable_count")
        ini_bits: list[str] = []
        if req_count is not None:
            ini_bits.append(f"{req_count} reqs")
        if var_count is not None:
            ini_bits.append(f"{var_count} vars")
        if isinstance(eff, (int, float)):
            ini_bits.append(f"{eff:.0f}% pack")
        if ini_bits:
            parts.append(f"INI: {', '.join(ini_bits)}")

    if loopback is not None:
        passed = bool(loopback.get("passed"))
        csv_cnt = int(loopback.get("csv_signals_verified", 0))
        ini_cnt = int(loopback.get("ini_signals_verified", 0))
        icon = "PASS" if passed else "FAIL"
        parts.append(f"Loopback {icon} ({csv_cnt} CSV / {ini_cnt} INI)")

    return "  ·  ".join(parts)


def format_scorecard_dimensions(scorecard: QualityScorecard) -> str:
    """Format the 5 QualityScorecard dimension scores into a compact breakdown line."""
    dims = scorecard.dimensions
    return (
        f"Pillars {dims.get('syntax_and_pillars', 0)}/40  |  "
        f"Overlap {dims.get('overlap_hygiene', 0)}/15  |  "
        f"Tags {dims.get('semantic_tags', 0)}/20  |  "
        f"Units/Scale {dims.get('units_and_scaling', 0)}/15  |  "
        f"Verif/Pack {dims.get('verification_and_packing', 0)}/10"
    )


def create_scorecard_banner(
    parent: Any,
    *,
    use_ctk: bool,
    initial_text: str = "Quality Scorecard: Run conversion or validation to compute score",
) -> tuple[Any, Any, Any]:
    """Create a compact QualityScorecard banner returning (frame, lbl_headline, lbl_dims)."""
    use_ctk_local = bool(use_ctk and HAS_CUSTOMTKINTER and ctk is not None)
    if use_ctk_local:
        frame = ctk.CTkFrame(parent, corner_radius=8)
        lbl_headline = ctk.CTkLabel(
            frame,
            text=initial_text,
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        lbl_headline.pack(anchor="w", padx=12, pady=(6, 0))
        lbl_dims = ctk.CTkLabel(
            frame,
            text="",
            font=ctk.CTkFont(size=11),
            text_color="#94A3B8",
        )
        lbl_dims.pack(anchor="w", padx=12, pady=(0, 6))
        return frame, lbl_headline, lbl_dims

    frame = ttk.Frame(parent)
    lbl_headline = ttk.Label(frame, text=initial_text, font=("Segoe UI", 9, "bold"))
    lbl_headline.pack(anchor="w", padx=8, pady=(4, 0))
    lbl_dims = ttk.Label(frame, text="", font=("Segoe UI", 8))
    lbl_dims.pack(anchor="w", padx=8, pady=(0, 4))
    return frame, lbl_headline, lbl_dims


def update_scorecard_banner(
    lbl_headline: Any,
    lbl_dims: Any,
    scorecard: QualityScorecard | None,
    *,
    use_ctk: bool,
    ini_stats: dict[str, Any] | None = None,
    loopback: dict[str, Any] | None = None,
    empty_text: str = "Quality Scorecard: Not computed",
) -> None:
    """Update headline and dimensions labels for a QualityScorecard safely across CTk/ttk."""
    if lbl_headline is None or lbl_dims is None:
        return
    if scorecard is None:
        if use_ctk and HAS_CUSTOMTKINTER and ctk is not None:
            lbl_headline.configure(text=empty_text, text_color="#94A3B8")
        else:
            lbl_headline.configure(text=empty_text)
        lbl_dims.configure(text="")
        return

    headline = format_scorecard_headline(scorecard, ini_stats=ini_stats, loopback=loopback)
    dims_text = format_scorecard_dimensions(scorecard)
    if use_ctk and HAS_CUSTOMTKINTER and ctk is not None:
        lbl_headline.configure(text=headline, text_color=scorecard_grade_color(scorecard.grade))
    else:
        lbl_headline.configure(text=headline)
    lbl_dims.configure(text=dims_text)
