"""Loopback Modbus TCP equipment simulator and closed-loop CSV/INI pollers.

Implementation lives in cohesive sibling modules; this module remains the
stable public import path and ``python -m`` entry point.
"""

from __future__ import annotations

import argparse
import json
import sys
from collections.abc import Sequence

from DefFileGenerator.core.protocol_intel import VALID_BYTE_ORDERS as VALID_BYTE_ORDERS
from DefFileGenerator.core.protocol_intel import apply_byte_order as apply_byte_order
from DefFileGenerator.virtual_lab.definition_pollers import (
    _decode_ini_variable as _decode_ini_variable,
)
from DefFileGenerator.virtual_lab.definition_pollers import _sunpm_dtype as _sunpm_dtype
from DefFileGenerator.virtual_lab.definition_pollers import poll_sunpm_csv as poll_sunpm_csv
from DefFileGenerator.virtual_lab.definition_pollers import poll_webdynsun_ini as poll_webdynsun_ini
from DefFileGenerator.virtual_lab.fault_injection import EXCEPTION_CODES as EXCEPTION_CODES
from DefFileGenerator.virtual_lab.fault_injection import FaultInjector as FaultInjector
from DefFileGenerator.virtual_lab.fault_injection import FaultMode as FaultMode
from DefFileGenerator.virtual_lab.loopback_verify import SynthesizedUnit as SynthesizedUnit
from DefFileGenerator.virtual_lab.loopback_verify import (
    _encode_synthetic_raw as _encode_synthetic_raw,
)
from DefFileGenerator.virtual_lab.loopback_verify import _values_match as _values_match
from DefFileGenerator.virtual_lab.loopback_verify import _wire_word_masks as _wire_word_masks
from DefFileGenerator.virtual_lab.loopback_verify import build_unit_from_csv as build_unit_from_csv
from DefFileGenerator.virtual_lab.loopback_verify import (
    verify_definition_loopback as verify_definition_loopback,
)
from DefFileGenerator.virtual_lab.register_codec import _MAX_READ_BITS as _MAX_READ_BITS
from DefFileGenerator.virtual_lab.register_codec import _MAX_READ_REGS as _MAX_READ_REGS
from DefFileGenerator.virtual_lab.register_codec import _NON_NUMERIC_BASES as _NON_NUMERIC_BASES
from DefFileGenerator.virtual_lab.register_codec import _SOCKET_TIMEOUT_S as _SOCKET_TIMEOUT_S
from DefFileGenerator.virtual_lab.register_codec import _SPLIT64_PREFIX as _SPLIT64_PREFIX
from DefFileGenerator.virtual_lab.register_codec import _TYPE_WORDS as _TYPE_WORDS
from DefFileGenerator.virtual_lab.register_codec import (
    _apply_swap_for_encoding as _apply_swap_for_encoding,
)
from DefFileGenerator.virtual_lab.register_codec import (
    _is_non_numeric_type as _is_non_numeric_type,
)
from DefFileGenerator.virtual_lab.register_codec import _pack_words as _pack_words
from DefFileGenerator.virtual_lab.register_codec import (
    _parse_sunpm_address as _parse_sunpm_address,
)
from DefFileGenerator.virtual_lab.register_codec import (
    _parse_sunpm_address_details as _parse_sunpm_address_details,
)
from DefFileGenerator.virtual_lab.register_codec import _reorder_words as _reorder_words
from DefFileGenerator.virtual_lab.register_codec import (
    _word_count_for_type as _word_count_for_type,
)
from DefFileGenerator.virtual_lab.register_codec import decode_registers as decode_registers
from DefFileGenerator.virtual_lab.register_codec import decode_typed_value as decode_typed_value
from DefFileGenerator.virtual_lab.register_codec import encode_f32 as encode_f32
from DefFileGenerator.virtual_lab.register_codec import encode_f64 as encode_f64
from DefFileGenerator.virtual_lab.register_codec import encode_i16 as encode_i16
from DefFileGenerator.virtual_lab.register_codec import encode_i32 as encode_i32
from DefFileGenerator.virtual_lab.register_codec import encode_i64 as encode_i64
from DefFileGenerator.virtual_lab.register_codec import encode_ip as encode_ip
from DefFileGenerator.virtual_lab.register_codec import encode_ipv6 as encode_ipv6
from DefFileGenerator.virtual_lab.register_codec import encode_mac as encode_mac
from DefFileGenerator.virtual_lab.register_codec import encode_raw as encode_raw
from DefFileGenerator.virtual_lab.register_codec import encode_string as encode_string
from DefFileGenerator.virtual_lab.register_codec import encode_u16 as encode_u16
from DefFileGenerator.virtual_lab.register_codec import encode_u32 as encode_u32
from DefFileGenerator.virtual_lab.register_codec import encode_u64 as encode_u64
from DefFileGenerator.virtual_lab.sim_client import _open_modbus_socket as _open_modbus_socket
from DefFileGenerator.virtual_lab.sim_client import _read_bits_on_sock as _read_bits_on_sock
from DefFileGenerator.virtual_lab.sim_client import (
    _read_registers_on_sock as _read_registers_on_sock,
)
from DefFileGenerator.virtual_lab.sim_client import read_bits as read_bits
from DefFileGenerator.virtual_lab.sim_client import read_coils as read_coils
from DefFileGenerator.virtual_lab.sim_client import read_discrete_inputs as read_discrete_inputs
from DefFileGenerator.virtual_lab.sim_client import read_registers as read_registers
from DefFileGenerator.virtual_lab.sim_self_test import _assert_close as _assert_close
from DefFileGenerator.virtual_lab.sim_self_test import run_self_test as run_self_test
from DefFileGenerator.virtual_lab.sim_server import EquipmentUnit as EquipmentUnit
from DefFileGenerator.virtual_lab.sim_server import VirtualModbusServer as VirtualModbusServer
from DefFileGenerator.virtual_lab.sim_server import _ModbusHandler as _ModbusHandler
from DefFileGenerator.virtual_lab.sim_server import _ModbusTCPServer as _ModbusTCPServer
from DefFileGenerator.virtual_lab.sim_server import _pack_bits_lsb as _pack_bits_lsb
from DefFileGenerator.virtual_lab.sim_server import _recv_exact as _recv_exact
from DefFileGenerator.virtual_lab.sim_server import _unpack_bits_lsb as _unpack_bits_lsb
from DefFileGenerator.virtual_lab.sim_server import (
    build_default_lab_units as build_default_lab_units,
)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--self-test",
        action="store_true",
        help="Run closed-loop verification against simulated Inverter, Meter, and BESS units.",
    )
    args = parser.parse_args(argv)
    if args.self_test:
        summary = run_self_test()
        print(json.dumps(summary))
        return 0
    parser.print_help()
    return 1


if __name__ == "__main__":
    sys.exit(main())
