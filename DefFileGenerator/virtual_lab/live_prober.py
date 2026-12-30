"""Read-only-by-default live Modbus commissioning prober, fingerprinter, and SunSpec scanner.

Implementation lives in cohesive sibling modules; this module remains the
stable public import path.
"""

from __future__ import annotations

from DefFileGenerator.sunspec.models_registry import get_sunspec_model as get_sunspec_model
from DefFileGenerator.virtual_lab.live_constants import _BYTE_ORDER_SUFFIX as _BYTE_ORDER_SUFFIX
from DefFileGenerator.virtual_lab.live_constants import _MAX_READ_COILS as _MAX_READ_COILS
from DefFileGenerator.virtual_lab.live_constants import _MAX_READ_REGS as _MAX_READ_REGS
from DefFileGenerator.virtual_lab.live_constants import _MAX_SUNSPEC_MODELS as _MAX_SUNSPEC_MODELS
from DefFileGenerator.virtual_lab.live_constants import _MAX_TOTAL_COUNT as _MAX_TOTAL_COUNT
from DefFileGenerator.virtual_lab.live_constants import _READ_ONLY_FCS as _READ_ONLY_FCS
from DefFileGenerator.virtual_lab.live_constants import _TYPE_WORD_MAP as _TYPE_WORD_MAP
from DefFileGenerator.virtual_lab.live_constants import _VALID_BYTE_ORDERS as _VALID_BYTE_ORDERS
from DefFileGenerator.virtual_lab.live_constants import _WRITE_FCS as _WRITE_FCS
from DefFileGenerator.virtual_lab.live_engine import LiveProber as LiveProber
from DefFileGenerator.virtual_lab.live_engine import (
    _categorize_sunspec_model as _categorize_sunspec_model,
)
from DefFileGenerator.virtual_lab.live_engine import (
    _word_count_for_probe_type as _word_count_for_probe_type,
)
from DefFileGenerator.virtual_lab.live_errors import ModbusProtocolError as ModbusProtocolError
from DefFileGenerator.virtual_lab.live_errors import (
    OptionalDependencyError as OptionalDependencyError,
)
from DefFileGenerator.virtual_lab.live_errors import ReadOnlySafetyError as ReadOnlySafetyError
from DefFileGenerator.virtual_lab.live_results import (
    AddressFingerprintResult as AddressFingerprintResult,
)
from DefFileGenerator.virtual_lab.live_results import AddressProbeSpec as AddressProbeSpec
from DefFileGenerator.virtual_lab.live_results import (
    DiscoveredSunSpecModel as DiscoveredSunSpecModel,
)
from DefFileGenerator.virtual_lab.live_results import (
    EndiannessFingerprintResult as EndiannessFingerprintResult,
)
from DefFileGenerator.virtual_lab.live_results import LiveRegisterCheck as LiveRegisterCheck
from DefFileGenerator.virtual_lab.live_results import LiveVerifyReport as LiveVerifyReport
from DefFileGenerator.virtual_lab.live_results import (
    SunSpecDiscoveryResult as SunSpecDiscoveryResult,
)
from DefFileGenerator.virtual_lab.live_verify import (
    verify_live_definition as verify_live_definition,
)
from DefFileGenerator.virtual_lab.modbus_crc import append_crc16 as append_crc16
from DefFileGenerator.virtual_lab.modbus_crc import crc16_modbus as crc16_modbus
from DefFileGenerator.virtual_lab.modbus_crc import verify_crc16 as verify_crc16
from DefFileGenerator.virtual_lab.modbus_transport import ModbusTransport as ModbusTransport
from DefFileGenerator.virtual_lab.modbus_transport import (
    RtuModbusTransport as RtuModbusTransport,
)
from DefFileGenerator.virtual_lab.modbus_transport import TargetIdentity as TargetIdentity
from DefFileGenerator.virtual_lab.modbus_transport import (
    TcpModbusTransport as TcpModbusTransport,
)
from DefFileGenerator.virtual_lab.modbus_transport import (
    _build_transport_for_target as _build_transport_for_target,
)
from DefFileGenerator.virtual_lab.modbus_transport import (
    _parse_tcp_endpoint as _parse_tcp_endpoint,
)
from DefFileGenerator.virtual_lab.modbus_transport import (
    _read_exact_stream as _read_exact_stream,
)
from DefFileGenerator.virtual_lab.modbus_transport import (
    _recv_exact_socket as _recv_exact_socket,
)
from DefFileGenerator.virtual_lab.modbus_transport import _unpack_bits as _unpack_bits
from DefFileGenerator.virtual_lab.modbus_transport import _validate_fc_int as _validate_fc_int
from DefFileGenerator.virtual_lab.modbus_transport import (
    _validate_int_bounds as _validate_int_bounds,
)
from DefFileGenerator.virtual_lab.modbus_transport import (
    _validate_read_span as _validate_read_span,
)
from DefFileGenerator.virtual_lab.modbus_transport import _validate_timeout as _validate_timeout
from DefFileGenerator.virtual_lab.register_codec import _parse_sunpm_address as _parse_sunpm_address
from DefFileGenerator.virtual_lab.register_codec import (
    _word_count_for_type as _word_count_for_type,
)
from DefFileGenerator.virtual_lab.register_codec import decode_registers as decode_registers
