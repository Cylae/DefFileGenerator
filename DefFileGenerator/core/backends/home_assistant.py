"""Home Assistant `modbus:` YAML lowering backend."""

from __future__ import annotations

import json
import re
from typing import Any

from DefFileGenerator.core.backends.base import (
    BackendArtifact,
    BackendContext,
    BackendResult,
    safe_filename_stem,
)
from DefFileGenerator.core.ir import IRModel, IRRegister

_SLUG_RE = re.compile(r"[^a-z0-9_]+")

_IR_TO_HA_DATA_TYPE: dict[str, str] = {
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
    "BITS": "uint16",
    "BITFIELD16": "uint16",
    "BITFIELD32": "uint32",
    "STRING": "string",
    "RAW": "string",
    "IP": "uint32",
    "IPV6": "string",
    "MAC": "string",
}

_ENDIAN_TO_HA_SWAP: dict[str, str | None] = {
    "ABCD": None,
    "CDAB": "word",
    "BADC": "byte",
    "DCBA": "word_byte",
}


def _ha_slug(text: str) -> str:
    return _SLUG_RE.sub("_", text.lower()).strip("_") or "register"


def _ha_data_type(reg: IRRegister) -> str:
    if reg.data_type.startswith("STR"):
        return "string"
    return _IR_TO_HA_DATA_TYPE.get(reg.data_type, "uint16")


def build_home_assistant_config(
    ir: IRModel,
    *,
    host: str = "192.168.1.100",
    port: int = 502,
    unit_id: int = 1,
) -> dict[str, Any]:
    """Build Home Assistant `modbus:` configuration dictionary with strict write gating."""
    hub_slug = _ha_slug(f"{ir.manufacturer}_{ir.model}")
    sensors: list[dict[str, Any]] = []
    binary_sensors: list[dict[str, Any]] = []
    switches: list[dict[str, Any]] = []
    used_uids: set[str] = set()

    for idx, reg in enumerate(ir.registers, start=1):
        if reg.webdyn_action == "0":
            continue
        base_uid = f"{hub_slug}_{_ha_slug(reg.tag or reg.name)}_{reg.read_fc}_{reg.address}"
        uid = base_uid if base_uid not in used_uids else f"{base_uid}_{idx}"
        used_uids.add(uid)

        # Strictly gate write entities on writable coil/holding registers.
        if reg.is_writable and reg.write_fc in {5, 6, 15, 16} and reg.read_fc in {1, 3}:
            write_type = "coil" if reg.read_fc == 1 else "holding"
            sw: dict[str, Any] = {
                "name": reg.name,
                "unique_id": uid,
                "slave": int(unit_id),
                "address": reg.address,
                "write_type": write_type,
                "command_on": 1,
                "command_off": 0,
            }
            switches.append(sw)
            if reg.read_fc == 1:
                continue

        if reg.read_fc in {1, 2}:
            bs: dict[str, Any] = {
                "name": reg.name,
                "unique_id": uid,
                "slave": int(unit_id),
                "address": reg.address,
                "input_type": "coil" if reg.read_fc == 1 else "discrete_input",
            }
            binary_sensors.append(bs)
            continue

        ha_dtype = _ha_data_type(reg)
        sensor: dict[str, Any] = {
            "name": reg.name,
            "unique_id": uid,
            "slave": int(unit_id),
            "address": reg.address,
            "input_type": "holding" if reg.read_fc == 3 else "input",
            "data_type": ha_dtype,
        }
        if ha_dtype == "string":
            sensor["count"] = reg.register_count
        swap = _ENDIAN_TO_HA_SWAP.get(reg.endianness)
        if swap and ha_dtype != "string":
            sensor["swap"] = swap
        if reg.factor != 1.0:
            sensor["scale"] = reg.factor
        if reg.offset != 0.0:
            sensor["offset"] = reg.offset
        if reg.unit:
            sensor["unit_of_measurement"] = reg.unit
        sensors.append(sensor)

    hub: dict[str, Any] = {
        "name": hub_slug,
        "type": "tcp",
        "host": host,
        "port": int(port),
    }
    if sensors:
        hub["sensors"] = sensors
    if binary_sensors:
        hub["binary_sensors"] = binary_sensors
    if switches:
        hub["switches"] = switches

    return {"modbus": [hub]}


def _dump_yaml(data: dict[str, Any]) -> str:
    try:
        import yaml  # type: ignore[import-untyped]

        return str(
            yaml.safe_dump(data, sort_keys=False, allow_unicode=True, default_flow_style=False)
        )
    except ImportError:
        return json.dumps(data, indent=2, ensure_ascii=False) + "\n"


class HomeAssistantBackend:
    """Lower Canonical IR v3 to Home Assistant `modbus:` YAML."""

    name: str = "home_assistant"
    aliases: tuple[str, ...] = ("home_assistant_yaml", "ha", "ha_yaml")

    def export(self, ir: IRModel, context: BackendContext | None = None) -> BackendResult:
        ctx = context or BackendContext()
        stem = safe_filename_stem(ir, ctx.filename_stem)
        cfg = build_home_assistant_config(ir, host=ctx.host, port=ctx.port, unit_id=ctx.unit_id)
        yaml_text = _dump_yaml(cfg)
        hub = cfg["modbus"][0]
        return BackendResult(
            target=self.name,
            success=True,
            artifacts=[
                BackendArtifact(
                    filename=f"{stem}_home_assistant.yaml",
                    content=yaml_text,
                    media_type="application/yaml; charset=utf-8",
                    encoding="utf-8",
                    description="Home Assistant modbus YAML integration config",
                )
            ],
            metadata={
                "sensors": len(hub.get("sensors", ())),
                "binary_sensors": len(hub.get("binary_sensors", ())),
                "switches": len(hub.get("switches", ())),
            },
        )


__all__ = ["HomeAssistantBackend", "build_home_assistant_config"]
