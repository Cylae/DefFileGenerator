"""Deterministic SunSpec JSON / PICS-compatible lowering backend."""

from __future__ import annotations

import json
from typing import Any

from DefFileGenerator.core.backends.base import (
    BackendArtifact,
    BackendContext,
    BackendResult,
    safe_filename_stem,
)
from DefFileGenerator.core.ir import IRModel, IRRegister

_IR_TO_SUNSPEC_TYPE: dict[str, str] = {
    "U8": "uint16",
    "I8": "int16",
    "U16": "uint16",
    "I16": "int16",
    "U32": "uint32",
    "I32": "int32",
    "U64": "uint64",
    "I64": "int64",
    "F32": "float32",
    "F64": "float64",
    "BITS": "bitfield16",
    "BITFIELD16": "bitfield16",
    "BITFIELD32": "bitfield32",
    "STRING": "string",
    "RAW": "string",
    "IP": "uint32",
    "IPV6": "string",
    "MAC": "uint64",
}


def _sunspec_type(reg: IRRegister) -> str:
    if reg.scale_factor_ref is None and reg.tag.endswith("_SF") and reg.data_type == "I16":
        return "sunssf"
    if reg.data_type.startswith("STR"):
        return "string"
    return _IR_TO_SUNSPEC_TYPE.get(reg.data_type, "uint16")


def build_sunspec_pics_payload(ir: IRModel) -> dict[str, Any]:
    """Build a deterministic SunSpec JSON/PICS-compatible representation from IR v3."""
    base_addr = ir.sunspec_base_address if ir.sunspec_base_address is not None else 40000
    sorted_regs = sorted(
        ir.registers, key=lambda r: (r.read_fc, r.address, r.bit_offset or 0, r.id)
    )

    points: list[dict[str, Any]] = []
    for reg in sorted_regs:
        symbol = reg.tag or reg.id
        point: dict[str, Any] = {
            "access": "rw" if reg.is_writable else "r",
            "address": reg.address,
            "data_type": _sunspec_type(reg),
            "endianness": reg.endianness,
            "factor": reg.factor,
            "fc": reg.read_fc,
            "label": reg.name,
            "name": symbol,
            "offset": reg.address - base_addr if reg.address >= base_addr else reg.address,
            "size": reg.register_count,
            "tag": reg.tag or None,
            "units": reg.unit,
            "value_offset": reg.offset,
        }
        if reg.scale_factor_ref:
            point["sf"] = reg.scale_factor_ref
        if reg.sentinels:
            point["sentinels"] = list(reg.sentinels)
        if reg.bitfields:
            point["symbols"] = [
                {"name": k, "value": v}
                for k, v in sorted(reg.bitfields.items(), key=lambda x: x[1])
            ]
        elif reg.enums:
            point["symbols"] = [
                {"name": v, "value": k}
                for k, v in sorted(reg.enums.items(), key=lambda x: str(x[0]))
            ]
        points.append(point)

    total_words = sum(r.register_count for r in sorted_regs)
    model_id = (
        103
        if ir.category.lower() == "inverter"
        else 203
        if ir.category.lower() == "meter"
        else 65000
    )
    if ir.metadata.get("sunspec_model_id"):
        try:
            model_id = int(ir.metadata["sunspec_model_id"])
        except (TypeError, ValueError):
            pass

    return {
        "schema": "sunspec-pics-json/1.0",
        "manufacturer": ir.manufacturer,
        "model": ir.model,
        "category": ir.category,
        "sunspec_base_address": base_addr,
        "models": [
            {
                "id": model_id,
                "name": f"{ir.manufacturer}_{ir.model}",
                "length": total_words,
                "count": len(points),
                "points": points,
            }
        ],
    }


class SunSpecJsonBackend:
    """Lower Canonical IR v3 to deterministic SunSpec JSON/PICS representation."""

    name: str = "sunspec_json"
    aliases: tuple[str, ...] = ("sunspec", "sunspec_pics", "pics_json")

    def export(self, ir: IRModel, context: BackendContext | None = None) -> BackendResult:
        ctx = context or BackendContext()
        stem = safe_filename_stem(ir, ctx.filename_stem)
        payload = build_sunspec_pics_payload(ir)
        text = (
            json.dumps(payload, indent=2, sort_keys=True, ensure_ascii=False, allow_nan=False)
            + "\n"
        )
        return BackendResult(
            target=self.name,
            success=True,
            artifacts=[
                BackendArtifact(
                    filename=f"{stem}_sunspec.json",
                    content=text,
                    media_type="application/json; charset=utf-8",
                    encoding="utf-8",
                    description="Deterministic SunSpec JSON / PICS representation",
                )
            ],
            metadata={"point_count": len(ir.registers)},
        )


__all__ = ["SunSpecJsonBackend", "build_sunspec_pics_payload"]
