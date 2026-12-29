"""Canonical IR v3 JSON lowering backend with strict schema validation."""

from __future__ import annotations

import json

from DefFileGenerator.core.backends.base import (
    BackendArtifact,
    BackendContext,
    BackendResult,
    safe_filename_stem,
)
from DefFileGenerator.core.ir import IRModel, validate_ir_schema


class IRJsonBackend:
    """Serialize Canonical IR v3 JSON and validate against `ir_schema_v3.json`."""

    name: str = "ir_json"
    aliases: tuple[str, ...] = ("ir", "json", "canonical_ir")

    def export(self, ir: IRModel, context: BackendContext | None = None) -> BackendResult:
        ctx = context or BackendContext()
        stem = safe_filename_stem(ir, ctx.filename_stem)
        payload = ir.model_dump(mode="json")
        errors = validate_ir_schema(payload)
        if errors:
            return BackendResult(
                target=self.name,
                success=False,
                diagnostics=[
                    {"line": 0, "severity": "ERROR", "code": "IR_SCHEMA_INVALID", "message": err}
                    for err in errors
                ],
            )
        text = (
            json.dumps(payload, indent=2, sort_keys=True, ensure_ascii=False, allow_nan=False)
            + "\n"
        )
        return BackendResult(
            target=self.name,
            success=True,
            artifacts=[
                BackendArtifact(
                    filename=f"{stem}_ir_v3.json",
                    content=text,
                    media_type="application/json; charset=utf-8",
                    encoding="utf-8",
                    description="Canonical Modbus IR v3 JSON validated against ir_schema_v3.json",
                )
            ],
            metadata={
                "ir_schema_version": ir.ir_schema_version,
                "register_count": len(ir.registers),
            },
        )


__all__ = ["IRJsonBackend"]
