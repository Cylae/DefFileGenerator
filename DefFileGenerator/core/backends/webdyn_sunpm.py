"""WebdynSunPM 11-column semicolon CSV lowering backend."""

from __future__ import annotations

import csv
import io
from typing import Any

from DefFileGenerator.core.backends.base import (
    BackendArtifact,
    BackendContext,
    BackendResult,
    safe_filename_stem,
)
from DefFileGenerator.core.ir import IRModel, ir_to_webdyn_rows
from DefFileGenerator.core.sanitization import normalize_protocol, sanitize_csv_field, sanitize_unit
from DefFileGenerator.core.validator import validate_csv_text_detailed


def render_webdyn_sunpm_csv(ir: IRModel) -> str:
    """Render an IRModel into strict CRLF UTF-8 (no BOM) 11-column WebdynSunPM CSV."""
    buf = io.StringIO(newline="")
    writer = csv.writer(buf, delimiter=";", lineterminator="\r\n")
    protocol = normalize_protocol(ir.protocol or "Modbus")
    writer.writerow(
        [
            sanitize_csv_field(protocol),
            sanitize_csv_field(ir.category or "Inverter"),
            sanitize_csv_field(ir.manufacturer or "Manufacturer"),
            sanitize_csv_field(ir.model or "Model"),
            sanitize_csv_field(ir.forced_write or ""),
            "",
            "",
            "",
            "",
            "",
            "",
        ]
    )
    for index, row in enumerate(ir_to_webdyn_rows(ir), start=1):
        writer.writerow(
            [
                str(index),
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
    text = buf.getvalue()
    return text.lstrip("\ufeff")


class WebdynSunPMBackend:
    """Lower Canonical IR v3 to WebdynSunPM 11-column CSV."""

    name: str = "webdyn_sunpm"
    aliases: tuple[str, ...] = ("csv", "sunpm", "webdyn_sunpm_csv")

    def export(self, ir: IRModel, context: BackendContext | None = None) -> BackendResult:
        if reason := ir.gateway_blocker():
            return BackendResult(
                target=self.name,
                success=False,
                diagnostics=[{"code": "UNRESOLVED_SOURCE", "severity": "ERROR", "message": reason}],
            )
        ctx = context or BackendContext()
        stem = safe_filename_stem(ir, ctx.filename_stem)
        csv_text = ctx.csv_content if ctx.csv_content is not None else render_webdyn_sunpm_csv(ir)
        csv_text = csv_text.lstrip("\ufeff")

        report = validate_csv_text_detailed(csv_text, filename=f"{stem}.csv", strict=True)
        diagnostics: list[dict[str, Any]] = [
            {
                "line": iss.line,
                "severity": iss.severity,
                "code": iss.code,
                "field": iss.field,
                "message": iss.message,
            }
            for iss in report.issues
        ]
        return BackendResult(
            target=self.name,
            success=report.is_valid,
            artifacts=[
                BackendArtifact(
                    filename=f"{stem}.csv",
                    content=csv_text,
                    media_type="text/csv; charset=utf-8",
                    encoding="utf-8",
                    description="WebdynSunPM 11-column semicolon CSV definition",
                )
            ],
            diagnostics=diagnostics,
            metadata={"register_count": report.register_count, "stats": report.stats},
        )


__all__ = ["WebdynSunPMBackend", "render_webdyn_sunpm_csv"]
