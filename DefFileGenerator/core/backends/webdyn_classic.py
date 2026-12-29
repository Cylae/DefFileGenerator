"""WebdynSun Classic (.ini) lowering backend."""

from __future__ import annotations

import csv
import io
from pathlib import Path
from typing import Any

from DefFileGenerator.core.backends.base import (
    BackendArtifact,
    BackendContext,
    BackendResult,
    safe_filename_stem,
)
from DefFileGenerator.core.backends.webdyn_sunpm import render_webdyn_sunpm_csv
from DefFileGenerator.core.ir import IRModel, ir_to_webdyn_rows
from DefFileGenerator.core.sanitization import sanitize_csv_field, sanitize_unit


def _rows_from_ir_or_csv(ir: IRModel, csv_content: str | None) -> list[list[str]]:
    if csv_content is not None:
        parsed = [
            r
            for r in csv.reader(
                io.StringIO(csv_content.lstrip("\ufeff"), newline=""), delimiter=";"
            )
            if r and any(r)
        ]
        return parsed[1:] if len(parsed) > 1 else []
    rows: list[list[str]] = []
    for idx, row in enumerate(ir_to_webdyn_rows(ir), start=1):
        rows.append(
            [
                str(idx),
                sanitize_csv_field(row["Info1"]),
                sanitize_csv_field(row["Info2"]),
                sanitize_csv_field(row["Info3"]),
                sanitize_csv_field(row["Info4"]),
                sanitize_csv_field(row["Name"]),
                sanitize_csv_field(row["Tag"]),
                sanitize_csv_field(row["CoefA"]),
                sanitize_csv_field(row["CoefB"]),
                sanitize_unit(row["Unit"]),
                sanitize_csv_field(row["Action"]),
            ]
        )
    return rows


class WebdynClassicBackend:
    """Lower Canonical IR v3 to WebdynSun Classic .ini format."""

    name: str = "webdyn_classic"
    aliases: tuple[str, ...] = ("ini", "classic", "webdynsun_ini")

    def export(self, ir: IRModel, context: BackendContext | None = None) -> BackendResult:
        from DefFileGenerator.core.models import UNREPRESENTABLE_CLASSIC_SWAPS
        from DefFileGenerator.webdynsun_ini import (
            _TYPE64,
            MAX_WEBDYNSUN_READ_REGS,
            _verify_ini_content,
            render_webdynsun_ini_from_rows,
        )

        ctx = context or BackendContext()
        stem = safe_filename_stem(ir, ctx.filename_stem)

        if ctx.ini_content is not None:
            ini_text = ctx.ini_content
            valid, issues = _verify_ini_content(Path(f"{stem}.ini"), ini_text.encode("utf-8"))
            diagnostics: list[dict[str, Any]] = [
                {"line": 0, "severity": "ERROR", "code": "INI_INVALID", "message": msg}
                for msg in issues
            ]
            return BackendResult(
                target=self.name,
                success=valid,
                artifacts=[
                    BackendArtifact(
                        filename=f"{stem}.ini",
                        content=ini_text,
                        media_type="text/plain; charset=utf-8",
                        encoding="utf-8",
                        description="WebdynSun Classic INI definition",
                    )
                ],
                diagnostics=diagnostics,
                metadata={"stats": ctx.ini_stats or {}},
            )

        csv_text = ctx.csv_content if ctx.csv_content is not None else render_webdyn_sunpm_csv(ir)
        data_rows = _rows_from_ir_or_csv(ir, csv_text)
        if not data_rows:
            return BackendResult(
                target=self.name,
                success=False,
                diagnostics=[
                    {
                        "line": 0,
                        "severity": "ERROR",
                        "code": "EMPTY_MODEL",
                        "message": "No registers available for Classic INI export.",
                    }
                ],
            )

        if any(
            len(r) > 3 and r[3].strip().upper() in UNREPRESENTABLE_CLASSIC_SWAPS for r in data_rows
        ):
            return BackendResult(
                target=self.name,
                success=False,
                diagnostics=[
                    {
                        "line": 0,
                        "severity": "ERROR",
                        "code": "UNREPRESENTABLE_ENDIAN",
                        "message": (
                            "Classic INI cannot represent non-native 16/32-bit byte swaps "
                            "without data corruption"
                        ),
                    }
                ],
            )

        max_gap = ctx.ini_max_gap if ctx.ini_optimize else 0
        max_read_regs = ctx.ini_max_read_regs if ctx.ini_optimize else MAX_WEBDYNSUN_READ_REGS
        diagnostics = []
        ini_stats: dict[str, Any] = {}
        try:
            ini_text, skipped = render_webdynsun_ini_from_rows(
                data_rows,
                split_64bit=ctx.ini_split_64bit,
                diagnostics=diagnostics,
                max_gap=max_gap,
                max_read_regs=max_read_regs,
                sort_for_packing=ctx.ini_optimize,
                stats=ini_stats,
            )
            if ctx.ini_split_64bit and skipped:
                raise ValueError("; ".join(skipped[:3]))
        except ValueError as exc:
            if not ctx.ini_split_64bit:
                return BackendResult(
                    target=self.name,
                    success=False,
                    diagnostics=[
                        {
                            "line": 0,
                            "severity": "ERROR",
                            "code": "INI_CONVERSION_FAILED",
                            "message": str(exc),
                        }
                    ],
                )
            has_64bit = any(
                len(r) > 3 and _TYPE64.fullmatch(r[3].strip().upper()) for r in data_rows
            )
            if has_64bit:
                diagnostics.append(
                    {
                        "line": 0,
                        "severity": "WARNING",
                        "code": "INI_SPLIT64_DROPPED_64BIT",
                        "field": "ini",
                        "message": (
                            "Classic INI fell back to split_64bit=False; 64-bit registers "
                            f"were omitted: {exc}"
                        ),
                    }
                )
            diagnostics.append(
                {
                    "line": 0,
                    "severity": "WARNING",
                    "code": "INI_FALLBACK_NO_SPLIT64",
                    "field": "ini",
                    "message": str(exc),
                }
            )
            ini_stats = {}
            ini_text, skipped = render_webdynsun_ini_from_rows(
                data_rows,
                split_64bit=False,
                diagnostics=diagnostics,
                max_gap=max_gap,
                max_read_regs=max_read_regs,
                sort_for_packing=ctx.ini_optimize,
                stats=ini_stats,
            )

        valid, issues = _verify_ini_content(Path(f"{stem}.ini"), ini_text.encode("utf-8"))
        for msg in issues:
            diagnostics.append(
                {"line": 0, "severity": "ERROR", "code": "INI_VERIFY_FAILED", "message": msg}
            )

        return BackendResult(
            target=self.name,
            success=valid,
            artifacts=[
                BackendArtifact(
                    filename=f"{stem}.ini",
                    content=ini_text,
                    media_type="text/plain; charset=utf-8",
                    encoding="utf-8",
                    description="WebdynSun Classic INI definition",
                )
            ],
            diagnostics=diagnostics,
            metadata={"stats": ini_stats, "skipped": skipped},
        )


__all__ = ["WebdynClassicBackend"]
