"""Load and validate Canonical Modbus IR v3 JSON Schema."""

from __future__ import annotations

import importlib.resources
import json
from collections.abc import Mapping
from functools import lru_cache
from pathlib import Path
from typing import Any

from DefFileGenerator.core.ir_models import IRModel


@lru_cache(maxsize=1)
def load_ir_schema_v3() -> dict[str, Any]:
    """Load the authoritative JSON Schema for Canonical Modbus IR v3."""
    try:
        raw = (
            importlib.resources.files("DefFileGenerator.core")
            .joinpath("ir_schema_v3.json")
            .read_text(encoding="utf-8")
        )
    except (FileNotFoundError, ModuleNotFoundError):
        raw = Path(__file__).resolve().with_name("ir_schema_v3.json").read_text(encoding="utf-8")
    loaded: dict[str, Any] = json.loads(raw)
    return loaded


def validate_ir_schema(payload: Mapping[str, Any]) -> list[str]:
    """Validate an IR v3 JSON dictionary against `ir_schema_v3.json` rules."""
    schema = load_ir_schema_v3()
    errors: list[str] = []

    required_top = set(schema.get("required", ()))
    allowed_top = set(schema.get("properties", {}).keys())
    for req in sorted(required_top):
        if req not in payload:
            errors.append(f"Missing required field {req!r}")
    for key in payload:
        if key not in allowed_top:
            errors.append(f"Unexpected top-level property {key!r}")

    if payload.get("ir_schema_version") != "3.0":
        errors.append(f"Expected ir_schema_version='3.0', got {payload.get('ir_schema_version')!r}")

    for str_key in ("manufacturer", "model", "category", "protocol"):
        val = payload.get(str_key)
        if not isinstance(val, str) or not val.strip():
            errors.append(f"Field {str_key!r} must be a non-empty string")

    if isinstance(payload.get("sunspec_base_address"), bool):
        errors.append("Field 'sunspec_base_address' must not be boolean")

    regs = payload.get("registers")
    if not isinstance(regs, list):
        errors.append("Field 'registers' must be an array")
        return errors

    reg_def = schema["$defs"]["IRRegister"]
    reg_required = set(reg_def["required"])
    reg_allowed = set(reg_def["properties"].keys())
    reg_numeric_fields = (
        "address",
        "read_fc",
        "write_fc",
        "register_count",
        "bit_offset",
        "bit_width",
        "byte_length",
        "factor",
        "offset",
        "discovery_action_code",
    )
    for idx, reg in enumerate(regs):
        if not isinstance(reg, Mapping):
            errors.append(f"registers[{idx}] must be an object")
            continue
        for req in sorted(reg_required):
            if req not in reg:
                errors.append(f"registers[{idx}] missing required field {req!r}")
        for key in reg:
            if key not in reg_allowed:
                errors.append(f"registers[{idx}] has unexpected property {key!r}")
        for num_field in reg_numeric_fields:
            if isinstance(reg.get(num_field), bool):
                errors.append(f"registers[{idx}].{num_field} must not be boolean")
        tag_attr = reg.get("tag_attribution")
        if isinstance(tag_attr, Mapping) and isinstance(tag_attr.get("confidence"), bool):
            errors.append(f"registers[{idx}].tag_attribution.confidence must not be boolean")
        src_fact = reg.get("source_fact")
        if isinstance(src_fact, Mapping):
            for sf_num in ("page_number", "table_index", "extraction_confidence"):
                if isinstance(src_fact.get(sf_num), bool):
                    errors.append(f"registers[{idx}].source_fact.{sf_num} must not be boolean")
        sentinels = reg.get("sentinels")
        if isinstance(sentinels, list) and any(isinstance(s, bool) for s in sentinels):
            errors.append(f"registers[{idx}].sentinels must not contain booleans")

    if not errors:
        try:
            IRModel.model_validate(dict(payload))
        except Exception as exc:
            errors.append(str(exc))
    return errors
