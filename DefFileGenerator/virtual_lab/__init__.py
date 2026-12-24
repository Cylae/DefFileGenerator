"""Virtual loopback Modbus TCP lab for closed-loop CSV and INI verification."""

from __future__ import annotations

from importlib import import_module
from typing import Any

__all__ = [
    "EquipmentUnit",
    "VirtualModbusServer",
    "build_default_lab_units",
    "decode_registers",
    "encode_f32",
    "encode_f64",
    "encode_i16",
    "encode_i32",
    "encode_i64",
    "encode_u16",
    "encode_u32",
    "encode_u64",
    "poll_sunpm_csv",
    "poll_webdynsun_ini",
    "read_registers",
    "run_self_test",
    "verify_definition_loopback",
]


def __getattr__(name: str) -> Any:
    if name in __all__:
        module = import_module("DefFileGenerator.virtual_lab.modbus_sim")
        return getattr(module, name)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
