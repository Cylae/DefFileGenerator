"""Virtual loopback Modbus TCP lab, fault injector, and read-only live prober."""

from __future__ import annotations

from importlib import import_module
from typing import Any

_MODBUS_SIM = "DefFileGenerator.virtual_lab.modbus_sim"
_FAULT_INJECTION = "DefFileGenerator.virtual_lab.fault_injection"
_LIVE_PROBER = "DefFileGenerator.virtual_lab.live_prober"

_EXPORTS: dict[str, str] = {
    # modbus_sim
    "EquipmentUnit": _MODBUS_SIM,
    "SynthesizedUnit": _MODBUS_SIM,
    "VirtualModbusServer": _MODBUS_SIM,
    "build_default_lab_units": _MODBUS_SIM,
    "build_unit_from_csv": _MODBUS_SIM,
    "decode_registers": _MODBUS_SIM,
    "decode_typed_value": _MODBUS_SIM,
    "encode_f32": _MODBUS_SIM,
    "encode_f64": _MODBUS_SIM,
    "encode_i16": _MODBUS_SIM,
    "encode_i32": _MODBUS_SIM,
    "encode_i64": _MODBUS_SIM,
    "encode_ip": _MODBUS_SIM,
    "encode_ipv6": _MODBUS_SIM,
    "encode_mac": _MODBUS_SIM,
    "encode_raw": _MODBUS_SIM,
    "encode_string": _MODBUS_SIM,
    "encode_u16": _MODBUS_SIM,
    "encode_u32": _MODBUS_SIM,
    "encode_u64": _MODBUS_SIM,
    "poll_sunpm_csv": _MODBUS_SIM,
    "poll_webdynsun_ini": _MODBUS_SIM,
    "read_bits": _MODBUS_SIM,
    "read_coils": _MODBUS_SIM,
    "read_discrete_inputs": _MODBUS_SIM,
    "read_registers": _MODBUS_SIM,
    "run_self_test": _MODBUS_SIM,
    "verify_definition_loopback": _MODBUS_SIM,
    # fault_injection
    "EXCEPTION_CODES": _FAULT_INJECTION,
    "FaultInjector": _FAULT_INJECTION,
    "FaultMode": _FAULT_INJECTION,
    "FaultRule": _FAULT_INJECTION,
    "make_single_fault": _FAULT_INJECTION,
    # live_prober
    "AddressFingerprintResult": _LIVE_PROBER,
    "AddressProbeSpec": _LIVE_PROBER,
    "DiscoveredSunSpecModel": _LIVE_PROBER,
    "EndiannessFingerprintResult": _LIVE_PROBER,
    "LiveProber": _LIVE_PROBER,
    "LiveRegisterCheck": _LIVE_PROBER,
    "LiveVerifyReport": _LIVE_PROBER,
    "ModbusProtocolError": _LIVE_PROBER,
    "ModbusTransport": _LIVE_PROBER,
    "OptionalDependencyError": _LIVE_PROBER,
    "ReadOnlySafetyError": _LIVE_PROBER,
    "RtuModbusTransport": _LIVE_PROBER,
    "SunSpecDiscoveryResult": _LIVE_PROBER,
    "TargetIdentity": _LIVE_PROBER,
    "TcpModbusTransport": _LIVE_PROBER,
    "append_crc16": _LIVE_PROBER,
    "crc16_modbus": _LIVE_PROBER,
    "verify_crc16": _LIVE_PROBER,
    "verify_live_definition": _LIVE_PROBER,
}

__all__ = list(_EXPORTS)


def __getattr__(name: str) -> Any:
    module_name = _EXPORTS.get(name)
    if module_name is not None:
        module = import_module(module_name)
        return getattr(module, name)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
