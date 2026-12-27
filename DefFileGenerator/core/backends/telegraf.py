"""Telegraf `[[inputs.modbus]]` TOML lowering backend."""

from __future__ import annotations

import json

from DefFileGenerator.core.backends.base import (
    BackendArtifact,
    BackendContext,
    BackendResult,
    safe_filename_stem,
)
from DefFileGenerator.core.ir import IRModel, IRRegister

_IR_TO_TELEGRAF_TYPE: dict[str, str] = {
    "U8": "UINT16",
    "I8": "INT16",
    "U16": "UINT16",
    "I16": "INT16",
    "U32": "UINT32",
    "I32": "INT32",
    "U64": "UINT64",
    "I64": "INT64",
    "F32": "FLOAT32-IEEE",
    "F64": "FLOAT64-IEEE",
    "BITS": "UINT16",
    "BITFIELD16": "UINT16",
    "BITFIELD32": "UINT32",
    "STRING": "STRING",
    "RAW": "STRING",
    "IP": "UINT32",
    "IPV6": "STRING",
    "MAC": "UINT64",
}


def _toml_str(value: str) -> str:
    # json.dumps produces valid double-quoted TOML strings except DEL (\x7f), which TOML forbids unescaped.
    return json.dumps(value, ensure_ascii=False).replace("\x7f", "\\u007f")


def _telegraf_type(reg: IRRegister) -> str:
    if reg.data_type.startswith("STR"):
        return "STRING"
    return _IR_TO_TELEGRAF_TYPE.get(reg.data_type, "UINT16")


def render_telegraf_toml(
    ir: IRModel,
    *,
    host: str = "192.168.1.100",
    port: int = 502,
    unit_id: int = 1,
) -> str:
    """Render valid `[[inputs.modbus]]` TOML configuration."""
    lines: list[str] = [
        "[[inputs.modbus]]",
        f"  name = {_toml_str(f'{ir.manufacturer}_{ir.model}')}",
        f"  slave_id = {int(unit_id)}",
        '  timeout = "2s"',
        f"  controller = {_toml_str(f'tcp://{host}:{int(port)}')}",
        '  configuration_type = "register"',
        "",
    ]

    holding = [r for r in ir.registers if r.webdyn_action != "0" and r.read_fc == 3]
    inputs = [r for r in ir.registers if r.webdyn_action != "0" and r.read_fc == 4]
    coils = [r for r in ir.registers if r.webdyn_action != "0" and r.read_fc == 1]
    discretes = [r for r in ir.registers if r.webdyn_action != "0" and r.read_fc == 2]

    def _append_registers(section: str, regs: list[IRRegister], *, is_bit: bool = False) -> None:
        if not regs:
            return
        lines.append(f"  {section} = [")
        for reg in regs:
            addr_list = ", ".join(str(reg.address + off) for off in range(reg.register_count))
            reg_name = reg.tag or reg.name
            if is_bit:
                lines.append(f"    {{ name = {_toml_str(reg_name)}, address = [{reg.address}] }},")
            else:
                ttype = _telegraf_type(reg)
                if ttype == "STRING":
                    lines.append(
                        f"    {{ name = {_toml_str(reg_name)}, byte_order = {_toml_str(reg.endianness)}, "
                        f'data_type = "STRING", address = [{addr_list}] }},'
                    )
                else:
                    lines.append(
                        f"    {{ name = {_toml_str(reg_name)}, byte_order = {_toml_str(reg.endianness)}, "
                        f"data_type = {_toml_str(ttype)}, scale = {reg.factor!r}, "
                        f"address = [{addr_list}] }},"
                    )
        lines.append("  ]")
        lines.append("")

    _append_registers("holding_registers", holding)
    _append_registers("input_registers", inputs)
    _append_registers("coils", coils, is_bit=True)
    _append_registers("discrete_inputs", discretes, is_bit=True)

    return "\n".join(lines).rstrip() + "\n"


class TelegrafBackend:
    """Lower Canonical IR v3 to Telegraf `[[inputs.modbus]]` TOML."""

    name: str = "telegraf"
    aliases: tuple[str, ...] = ("telegraf_toml", "influx_telegraf")

    def export(self, ir: IRModel, context: BackendContext | None = None) -> BackendResult:
        ctx = context or BackendContext()
        stem = safe_filename_stem(ir, ctx.filename_stem)
        toml_text = render_telegraf_toml(ir, host=ctx.host, port=ctx.port, unit_id=ctx.unit_id)
        return BackendResult(
            target=self.name,
            success=True,
            artifacts=[
                BackendArtifact(
                    filename=f"{stem}_telegraf.toml",
                    content=toml_text,
                    media_type="application/toml; charset=utf-8",
                    encoding="utf-8",
                    description="Telegraf [[inputs.modbus]] TOML configuration",
                )
            ],
            metadata={"register_count": len(ir.registers)},
        )


__all__ = ["TelegrafBackend", "render_telegraf_toml"]
