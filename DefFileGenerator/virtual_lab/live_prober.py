"""Read-only-by-default live Modbus commissioning prober, fingerprinter, and SunSpec scanner."""

from __future__ import annotations

import csv
import importlib
import math
import re
import socket
import struct
import threading
from collections import OrderedDict
from collections.abc import Callable, Mapping, Sequence
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Literal, Protocol, runtime_checkable

from DefFileGenerator.sunspec.models_registry import get_sunspec_model
from DefFileGenerator.virtual_lab.modbus_sim import (
    _parse_sunpm_address,
    _word_count_for_type,
    decode_registers,
)

_MAX_READ_REGS = 125
_MAX_READ_COILS = 2000
_MAX_TOTAL_COUNT = 10000
_MAX_SUNSPEC_MODELS = 64
_READ_ONLY_FCS: frozenset[int] = frozenset({1, 2, 3, 4})
_WRITE_FCS: frozenset[int] = frozenset({5, 6, 15, 16})
_VALID_BYTE_ORDERS: tuple[str, ...] = ("ABCD", "CDAB", "BADC", "DCBA")
_BYTE_ORDER_SUFFIX: dict[str, str] = {
    "ABCD": "",
    "CDAB": "_W",
    "BADC": "_B",
    "DCBA": "_WB",
}
_TYPE_WORD_MAP: dict[str, int] = {
    "BITS": 1,
    "U8": 1,
    "I8": 1,
    "U16": 1,
    "I16": 1,
    "U32": 2,
    "I32": 2,
    "S32": 2,
    "F32": 2,
    "IP": 2,
    "MAC": 3,
    "U64": 4,
    "I64": 4,
    "S64": 4,
    "F64": 4,
    "IPV6": 8,
}


class ReadOnlySafetyError(RuntimeError):
    """Raised when a write operation or mismatched target violates read-only safety."""

    def __init__(
        self,
        message: str = "Write operation blocked: live prober is in read-only mode.",
        *,
        code: str = "E_LIVE_READ_ONLY_VIOLATION",
    ) -> None:
        super().__init__(message)
        self.code = code


class OptionalDependencyError(RuntimeError):
    """Raised when an optional runtime dependency (such as pyserial for RTU) is missing."""

    def __init__(
        self,
        message: str,
        *,
        code: str = "E_RTU_DEPENDENCY_MISSING",
    ) -> None:
        super().__init__(message)
        self.code = code


class ModbusProtocolError(RuntimeError):
    """Raised when a Modbus target returns an exception frame or invalid protocol response."""

    def __init__(
        self,
        message: str,
        *,
        fc: int,
        address: int,
        exception_code: int | None = None,
    ) -> None:
        super().__init__(message)
        self.fc = fc
        self.address = address
        self.exception_code = exception_code


@dataclass(frozen=True)
class TargetIdentity:
    """Pinned Modbus target identity (transport, endpoint, unit_id)."""

    transport: Literal["tcp", "rtu"]
    endpoint: str
    unit_id: int

    def __post_init__(self) -> None:
        norm_transport = str(self.transport).strip().lower()
        if norm_transport not in {"tcp", "rtu"}:
            raise ValueError(f"Unsupported transport {self.transport!r}; expected 'tcp' or 'rtu'")
        object.__setattr__(self, "transport", norm_transport)

        if not isinstance(self.endpoint, str) or not self.endpoint.strip():
            raise ValueError("TargetIdentity.endpoint must be a non-empty string")
        object.__setattr__(self, "endpoint", self.endpoint.strip())

        if isinstance(self.unit_id, bool) or not isinstance(self.unit_id, int):
            raise ValueError(f"TargetIdentity.unit_id must be an integer, got {self.unit_id!r}")
        if norm_transport == "rtu" and not (1 <= self.unit_id <= 247):
            raise ValueError(f"RTU unit_id must be in 1..247, got {self.unit_id}")
        if norm_transport == "tcp" and not (0 <= self.unit_id <= 255):
            raise ValueError(f"TCP unit_id must be in 0..255, got {self.unit_id}")


def crc16_modbus(data: bytes) -> int:
    """Compute standard Modbus RTU CRC-16 (poly 0xA001, init 0xFFFF)."""
    crc = 0xFFFF
    for byte in data:
        crc ^= byte
        for _ in range(8):
            if crc & 0x0001:
                crc = (crc >> 1) ^ 0xA001
            else:
                crc >>= 1
    return crc & 0xFFFF


def append_crc16(frame: bytes) -> bytes:
    """Append little-endian Modbus RTU CRC-16 to an ADU payload."""
    return frame + struct.pack("<H", crc16_modbus(frame))


def verify_crc16(frame: bytes) -> bool:
    """Verify a complete Modbus RTU frame ending with a 2-byte little-endian CRC-16."""
    if len(frame) < 4:
        return False
    expected = crc16_modbus(frame[:-2])
    actual = int(struct.unpack("<H", frame[-2:])[0])
    return expected == actual


@runtime_checkable
class ModbusTransport(Protocol):
    """Abstract Modbus transport boundary (Action Sink / Boundary Guard)."""

    def read_coils(self, unit_id: int, address: int, count: int) -> list[bool]:
        """Read FC01 coils."""

    def read_discrete_inputs(self, unit_id: int, address: int, count: int) -> list[bool]:
        """Read FC02 discrete inputs."""

    def read_holding_registers(self, unit_id: int, address: int, count: int) -> list[int]:
        """Read FC03 holding registers."""

    def read_input_registers(self, unit_id: int, address: int, count: int) -> list[int]:
        """Read FC04 input registers."""

    def write_register(self, unit_id: int, address: int, value: int) -> None:
        """Write FC06 single holding register."""

    def close(self) -> None:
        """Release underlying I/O handles."""


def _validate_int_bounds(value: int, name: str, min_val: int, max_val: int) -> int:
    if isinstance(value, bool) or not isinstance(value, int):
        raise ValueError(f"{name} must be an integer, got {value!r}")
    if not (min_val <= value <= max_val):
        raise ValueError(f"{name} must be in {min_val}..{max_val}, got {value}")
    return value


def _validate_timeout(timeout: float) -> float:
    if isinstance(timeout, bool) or not isinstance(timeout, (int, float)):
        raise ValueError(f"timeout must be numeric, got {timeout!r}")
    val = float(timeout)
    if not math.isfinite(val) or val <= 0:
        raise ValueError(f"timeout must be positive and finite, got {timeout!r}")
    return val


def _validate_fc_int(fc: int) -> int:
    if isinstance(fc, bool) or not isinstance(fc, int):
        raise ValueError(f"Modbus function code must be an integer, got {fc!r}")
    return fc


def _validate_read_span(address: int, count: int) -> tuple[int, int]:
    addr = _validate_int_bounds(address, "address", 0, 65535)
    cnt = _validate_int_bounds(count, "count", 1, _MAX_TOTAL_COUNT)
    if addr + cnt > 65536:
        raise ValueError(f"Modbus span {addr}..{addr + cnt - 1} exceeds 65535")
    return addr, cnt


def _unpack_bits(payload: bytes, count: int) -> list[bool]:
    return [bool((payload[i // 8] >> (i % 8)) & 0x01) for i in range(count)]


def _recv_exact_socket(sock: socket.socket, size: int) -> bytes:
    chunks: list[bytes] = []
    remaining = size
    while remaining > 0:
        chunk = sock.recv(remaining)
        if not chunk:
            raise ConnectionAbortedError("Unexpected EOF while reading Modbus TCP frame")
        chunks.append(chunk)
        remaining -= len(chunk)
    return b"".join(chunks)


def _read_exact_stream(stream: Any, size: int) -> bytes:
    chunks: list[bytes] = []
    remaining = size
    while remaining > 0:
        chunk = bytes(stream.read(remaining))
        if not chunk:
            raise TimeoutError(f"Timed out reading {size} byte(s) from RTU serial port")
        chunks.append(chunk)
        remaining -= len(chunk)
    return b"".join(chunks)


class TcpModbusTransport:
    """Pure-stdlib bounded Modbus TCP transport over TCP sockets."""

    def __init__(self, host: str, port: int = 502, timeout: float = 2.0) -> None:
        if not isinstance(host, str) or not host.strip():
            raise ValueError("host must be a non-empty string")
        self.host = host.strip()
        self.port = _validate_int_bounds(port, "port", 1, 65535)
        self.timeout = _validate_timeout(timeout)
        self._sock: socket.socket | None = None
        self._trans_id = 1
        self._lock = threading.Lock()

    def _ensure_socket(self) -> socket.socket:
        if self._sock is None:
            sock = socket.create_connection((self.host, self.port), timeout=self.timeout)
            sock.settimeout(self.timeout)
            self._sock = sock
        return self._sock

    def _close_unlocked(self) -> None:
        if self._sock is not None:
            try:
                self._sock.close()
            except OSError:
                pass
            self._sock = None

    def close(self) -> None:
        with self._lock:
            self._close_unlocked()

    def __enter__(self) -> TcpModbusTransport:
        return self

    def __exit__(self, *_exc: object) -> None:
        self.close()

    def _exchange_pdu(self, unit_id: int, pdu: bytes, fc: int, address: int) -> bytes:
        uid = _validate_int_bounds(unit_id, "unit_id", 0, 255)
        with self._lock:
            sock = self._ensure_socket()
            wire_tid = self._trans_id & 0xFFFF
            self._trans_id = (self._trans_id + 1) & 0xFFFF or 1
            mbap = struct.pack(">HHHB", wire_tid, 0, len(pdu) + 1, uid)
            try:
                sock.sendall(mbap + pdu)
                header = _recv_exact_socket(sock, 8)
                r_tid, r_proto, r_len, r_uid, r_fc = struct.unpack(">HHHBB", header)
                if r_tid != wire_tid:
                    raise RuntimeError(f"Modbus TCP TID mismatch: {r_tid} != {wire_tid}")
                if r_proto != 0:
                    raise RuntimeError(f"Modbus TCP protocol ID mismatch: {r_proto} != 0")
                if r_len < 2 or r_len > 260:
                    raise RuntimeError(f"Modbus TCP invalid length: {r_len}")
                if r_uid != uid:
                    raise RuntimeError(f"Modbus TCP unit ID mismatch: {r_uid} != {uid}")
                body = _recv_exact_socket(sock, r_len - 2)
                if r_fc == (fc | 0x80):
                    exc_code = body[0] if body else 0
                    raise ModbusProtocolError(
                        f"Modbus exception FC={fc} addr={address}: code={exc_code}",
                        fc=fc,
                        address=address,
                        exception_code=exc_code,
                    )
                if r_fc != fc:
                    raise RuntimeError(f"Modbus TCP FC mismatch: {r_fc} != {fc}")
                return body
            except ModbusProtocolError:
                raise
            except Exception:
                self._close_unlocked()
                raise

    def _read_bits(self, unit_id: int, fc: int, address: int, count: int) -> list[bool]:
        addr, cnt = _validate_read_span(address, count)
        bits: list[bool] = []
        cursor = addr
        remaining = cnt
        while remaining > 0:
            chunk = min(remaining, _MAX_READ_COILS)
            pdu = struct.pack(">BHH", fc, cursor, chunk)
            body = self._exchange_pdu(unit_id, pdu, fc, cursor)
            if not body:
                raise RuntimeError("Empty Modbus TCP bit response")
            byte_count = body[0]
            expected_bytes = (chunk + 7) // 8
            payload = body[1:]
            if byte_count != expected_bytes or len(payload) != expected_bytes:
                raise RuntimeError(
                    f"Unexpected Modbus TCP bit byte_count={byte_count} (expected {expected_bytes})"
                )
            bits.extend(_unpack_bits(payload, chunk))
            cursor += chunk
            remaining -= chunk
        return bits

    def _read_words(self, unit_id: int, fc: int, address: int, count: int) -> list[int]:
        addr, cnt = _validate_read_span(address, count)
        words: list[int] = []
        cursor = addr
        remaining = cnt
        while remaining > 0:
            chunk = min(remaining, _MAX_READ_REGS)
            pdu = struct.pack(">BHH", fc, cursor, chunk)
            body = self._exchange_pdu(unit_id, pdu, fc, cursor)
            if not body:
                raise RuntimeError("Empty Modbus TCP register response")
            byte_count = body[0]
            payload = body[1:]
            if byte_count != chunk * 2 or len(payload) != chunk * 2:
                raise RuntimeError(
                    f"Unexpected Modbus TCP register byte_count={byte_count} (expected {chunk * 2})"
                )
            words.extend(
                struct.unpack(">H", payload[i : i + 2])[0] for i in range(0, byte_count, 2)
            )
            cursor += chunk
            remaining -= chunk
        return words

    def read_coils(self, unit_id: int, address: int, count: int) -> list[bool]:
        return self._read_bits(unit_id, 1, address, count)

    def read_discrete_inputs(self, unit_id: int, address: int, count: int) -> list[bool]:
        return self._read_bits(unit_id, 2, address, count)

    def read_holding_registers(self, unit_id: int, address: int, count: int) -> list[int]:
        return self._read_words(unit_id, 3, address, count)

    def read_input_registers(self, unit_id: int, address: int, count: int) -> list[int]:
        return self._read_words(unit_id, 4, address, count)

    def write_register(self, unit_id: int, address: int, value: int) -> None:
        addr = _validate_int_bounds(address, "address", 0, 65535)
        val = _validate_int_bounds(value, "value", 0, 0xFFFF)
        pdu = struct.pack(">BHH", 6, addr, val)
        body = self._exchange_pdu(unit_id, pdu, 6, addr)
        if len(body) != 4:
            raise RuntimeError(f"Unexpected FC06 response length: {len(body)}")
        r_addr, r_val = struct.unpack(">HH", body)
        if r_addr != addr or r_val != val:
            raise RuntimeError(f"FC06 echo mismatch: ({r_addr}, {r_val}) != ({addr}, {val})")


class RtuModbusTransport:
    """Bounded Modbus RTU serial transport with lazy pyserial import and CRC-16 framing."""

    def __init__(
        self,
        port: str,
        baudrate: int = 9600,
        parity: str = "N",
        stopbits: float = 1,
        bytesize: int = 8,
        timeout: float = 2.0,
        *,
        serial_factory: Callable[..., Any] | None = None,
    ) -> None:
        if not isinstance(port, str) or not port.strip():
            raise ValueError("port must be a non-empty serial port string")
        self.port = port.strip()
        self.baudrate = _validate_int_bounds(baudrate, "baudrate", 110, 4_000_000)
        norm_parity = str(parity).strip().upper()
        if norm_parity not in {"N", "E", "O", "M", "S"}:
            raise ValueError(f"Invalid RTU parity {parity!r}; expected N/E/O/M/S")
        self.parity = norm_parity
        if isinstance(stopbits, bool) or stopbits not in {1, 1.5, 2}:
            raise ValueError(f"Invalid RTU stopbits {stopbits!r}; expected 1, 1.5, or 2")
        self.stopbits = stopbits
        self.bytesize = _validate_int_bounds(bytesize, "bytesize", 7, 8)
        self.timeout = _validate_timeout(timeout)
        self._serial_factory = serial_factory
        self._serial: Any = None
        self._lock = threading.Lock()

    def _ensure_serial(self) -> Any:
        if self._serial is not None:
            return self._serial
        if self._serial_factory is not None:
            self._serial = self._serial_factory(
                port=self.port,
                baudrate=self.baudrate,
                parity=self.parity,
                stopbits=self.stopbits,
                bytesize=self.bytesize,
                timeout=self.timeout,
            )
            return self._serial
        try:
            serial_mod = importlib.import_module("serial")
        except ImportError as exc:
            raise OptionalDependencyError(
                "Modbus RTU transport requires 'pyserial' (not installed). "
                "Install pyserial or use Modbus TCP.",
                code="E_RTU_DEPENDENCY_MISSING",
            ) from exc
        serial_cls = getattr(serial_mod, "Serial", None)
        if serial_cls is None:
            raise OptionalDependencyError(
                "Imported 'serial' module does not provide Serial(). Install 'pyserial'.",
                code="E_RTU_DEPENDENCY_MISSING",
            )
        self._serial = serial_cls(
            port=self.port,
            baudrate=self.baudrate,
            parity=self.parity,
            stopbits=self.stopbits,
            bytesize=self.bytesize,
            timeout=self.timeout,
        )
        return self._serial

    def close(self) -> None:
        with self._lock:
            if self._serial is not None:
                close_fn = getattr(self._serial, "close", None)
                if callable(close_fn):
                    try:
                        close_fn()
                    except OSError:
                        pass
                self._serial = None

    def __enter__(self) -> RtuModbusTransport:
        return self

    def __exit__(self, *_exc: object) -> None:
        self.close()

    def _exchange_rtu(self, unit_id: int, pdu: bytes, fc: int, address: int) -> bytes:
        uid = _validate_int_bounds(unit_id, "unit_id", 1, 247)
        frame = append_crc16(bytes([uid]) + pdu)
        with self._lock:
            ser = self._ensure_serial()
            reset_in = getattr(ser, "reset_input_buffer", None)
            if callable(reset_in):
                reset_in()
            ser.write(frame)
            flush_fn = getattr(ser, "flush", None)
            if callable(flush_fn):
                flush_fn()
            hdr = _read_exact_stream(ser, 2)
            r_uid, r_fc = hdr[0], hdr[1]
            if r_uid != uid:
                raise RuntimeError(f"Modbus RTU unit ID mismatch: {r_uid} != {uid}")
            if r_fc == (fc | 0x80):
                tail = _read_exact_stream(ser, 3)
                full = hdr + tail
                if not verify_crc16(full):
                    raise RuntimeError("Modbus RTU exception frame CRC mismatch")
                exc_code = tail[0]
                raise ModbusProtocolError(
                    f"Modbus RTU exception FC={fc} addr={address}: code={exc_code}",
                    fc=fc,
                    address=address,
                    exception_code=exc_code,
                )
            if r_fc != fc:
                raise RuntimeError(f"Modbus RTU FC mismatch: {r_fc} != {fc}")
            if fc in _READ_ONLY_FCS:
                byte_count = _read_exact_stream(ser, 1)[0]
                if byte_count == 0 or byte_count > 250:
                    raise RuntimeError(f"Invalid Modbus RTU byte count: {byte_count}")
                tail = _read_exact_stream(ser, byte_count + 2)
                full = hdr + bytes([byte_count]) + tail
                if not verify_crc16(full):
                    raise RuntimeError("Modbus RTU response CRC mismatch")
                return tail[:-2]
            if fc == 6:
                tail = _read_exact_stream(ser, 6)
                full = hdr + tail
                if not verify_crc16(full):
                    raise RuntimeError("Modbus RTU FC06 CRC mismatch")
                return tail[:-2]
            raise RuntimeError(f"Unsupported Modbus RTU FC={fc}")

    def _read_bits(self, unit_id: int, fc: int, address: int, count: int) -> list[bool]:
        addr, cnt = _validate_read_span(address, count)
        bits: list[bool] = []
        cursor = addr
        remaining = cnt
        while remaining > 0:
            chunk = min(remaining, _MAX_READ_COILS)
            pdu = struct.pack(">BHH", fc, cursor, chunk)
            payload = self._exchange_rtu(unit_id, pdu, fc, cursor)
            expected_bytes = (chunk + 7) // 8
            if len(payload) != expected_bytes:
                raise RuntimeError(
                    f"Unexpected Modbus RTU bit payload length={len(payload)} (expected {expected_bytes})"
                )
            bits.extend(_unpack_bits(payload, chunk))
            cursor += chunk
            remaining -= chunk
        return bits

    def _read_words(self, unit_id: int, fc: int, address: int, count: int) -> list[int]:
        addr, cnt = _validate_read_span(address, count)
        words: list[int] = []
        cursor = addr
        remaining = cnt
        while remaining > 0:
            chunk = min(remaining, _MAX_READ_REGS)
            pdu = struct.pack(">BHH", fc, cursor, chunk)
            payload = self._exchange_rtu(unit_id, pdu, fc, cursor)
            if len(payload) != chunk * 2:
                raise RuntimeError(
                    f"Unexpected Modbus RTU register payload length={len(payload)} (expected {chunk * 2})"
                )
            words.extend(
                struct.unpack(">H", payload[i : i + 2])[0] for i in range(0, len(payload), 2)
            )
            cursor += chunk
            remaining -= chunk
        return words

    def read_coils(self, unit_id: int, address: int, count: int) -> list[bool]:
        return self._read_bits(unit_id, 1, address, count)

    def read_discrete_inputs(self, unit_id: int, address: int, count: int) -> list[bool]:
        return self._read_bits(unit_id, 2, address, count)

    def read_holding_registers(self, unit_id: int, address: int, count: int) -> list[int]:
        return self._read_words(unit_id, 3, address, count)

    def read_input_registers(self, unit_id: int, address: int, count: int) -> list[int]:
        return self._read_words(unit_id, 4, address, count)

    def write_register(self, unit_id: int, address: int, value: int) -> None:
        addr = _validate_int_bounds(address, "address", 0, 65535)
        val = _validate_int_bounds(value, "value", 0, 0xFFFF)
        pdu = struct.pack(">BHH", 6, addr, val)
        payload = self._exchange_rtu(unit_id, pdu, 6, addr)
        r_addr, r_val = struct.unpack(">HH", payload)
        if r_addr != addr or r_val != val:
            raise RuntimeError(f"RTU FC06 echo mismatch: ({r_addr}, {r_val}) != ({addr}, {val})")


@dataclass(frozen=True)
class AddressProbeSpec:
    """Signature register expectation used to fingerprint N vs N+1 vs N-1 addressing."""

    fc: int
    address: int
    dtype: str = "U16"
    expected_value: float | int | None = None
    expected_range: tuple[float, float] | None = None
    tolerance: float = 1e-3
    label: str = ""


@dataclass(frozen=True)
class AddressFingerprintResult:
    """Result of probing candidate address offset deltas (0, -1, 1)."""

    detected_convention: str
    offset_delta: int | None
    confidence: float
    evidence: list[str] = field(default_factory=list)
    candidate_scores: dict[int, float] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "detected_convention": self.detected_convention,
            "offset_delta": self.offset_delta,
            "confidence": self.confidence,
            "evidence": list(self.evidence),
            "candidate_scores": {str(k): v for k, v in self.candidate_scores.items()},
        }


@dataclass(frozen=True)
class EndiannessFingerprintResult:
    """Result of evaluating ABCD/CDAB/BADC/DCBA byte orders on a live register tuple."""

    detected_byte_order: str | None
    confidence: float
    decoded_candidates: dict[str, float | None] = field(default_factory=dict)
    evidence: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "detected_byte_order": self.detected_byte_order,
            "confidence": self.confidence,
            "decoded_candidates": dict(self.decoded_candidates),
            "evidence": list(self.evidence),
        }


@dataclass(frozen=True)
class DiscoveredSunSpecModel:
    """Metadata for one live SunSpec model discovered in the (ModelID, Length) chain."""

    model_id: int
    start_addr: int
    payload_addr: int
    length: int
    name: str
    description: str
    category: str
    point_count: int
    known_model: bool
    points: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class SunSpecDiscoveryResult:
    """Live SunSpec discovery scan summary."""

    found: bool
    fc: int | None
    base_address: int | None
    models: list[DiscoveredSunSpecModel] = field(default_factory=list)
    terminated: bool = False
    truncated: bool = False
    max_models_reached: bool = False
    scanned_bases: list[int] = field(default_factory=list)
    evidence: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "found": self.found,
            "fc": self.fc,
            "base_address": self.base_address,
            "models": [m.to_dict() for m in self.models],
            "terminated": self.terminated,
            "truncated": self.truncated,
            "max_models_reached": self.max_models_reached,
            "scanned_bases": list(self.scanned_bases),
            "evidence": list(self.evidence),
        }


@dataclass(frozen=True)
class LiveRegisterCheck:
    """Single-register read/decode outcome produced by verify_live_definition()."""

    index: int
    name: str
    tag: str
    fc: int
    address: int
    dtype: str
    raw_words: list[int]
    value: float | None
    scaled_value: float | None
    unit: str
    status: Literal["ok", "non_finite", "read_error", "skipped"]
    error: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "index": self.index,
            "name": self.name,
            "tag": self.tag,
            "fc": self.fc,
            "address": self.address,
            "dtype": self.dtype,
            "raw_words": list(self.raw_words),
            "value": (
                self.value if (self.value is not None and math.isfinite(self.value)) else None
            ),
            "scaled_value": (
                self.scaled_value
                if (self.scaled_value is not None and math.isfinite(self.scaled_value))
                else None
            ),
            "unit": self.unit,
            "status": self.status,
            "error": self.error,
        }


@dataclass(frozen=True)
class LiveVerifyReport:
    """Read-only live commissioning verification report for a WebdynSunPM CSV."""

    csv_path: str
    target: TargetIdentity
    passed: bool
    checked_count: int
    ok_count: int
    skipped_count: int
    read_errors: int
    non_finite_count: int
    checks: list[LiveRegisterCheck] = field(default_factory=list)
    address_fingerprint: AddressFingerprintResult | None = None
    endianness_fingerprint: EndiannessFingerprintResult | None = None
    diagnostics: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "csv_path": self.csv_path,
            "target": asdict(self.target),
            "passed": self.passed,
            "checked_count": self.checked_count,
            "ok_count": self.ok_count,
            "skipped_count": self.skipped_count,
            "read_errors": self.read_errors,
            "non_finite_count": self.non_finite_count,
            "checks": [c.to_dict() for c in self.checks],
            "address_fingerprint": (
                self.address_fingerprint.to_dict() if self.address_fingerprint is not None else None
            ),
            "endianness_fingerprint": (
                self.endianness_fingerprint.to_dict()
                if self.endianness_fingerprint is not None
                else None
            ),
            "diagnostics": list(self.diagnostics),
        }


def _parse_tcp_endpoint(endpoint: str) -> tuple[str, int]:
    clean = endpoint.strip()
    if clean.startswith("["):
        end_bracket = clean.find("]")
        if end_bracket == -1:
            raise ValueError(f"Malformed IPv6 TCP endpoint: {endpoint!r}")
        host = clean[1:end_bracket]
        rest = clean[end_bracket + 1 :]
        if rest.startswith(":"):
            return host, int(rest[1:])
        return host, 502
    if ":" in clean and clean.count(":") == 1:
        host, port_s = clean.split(":", 1)
        if not host.strip():
            raise ValueError(f"Malformed TCP endpoint: {endpoint!r}")
        return host.strip(), int(port_s)
    return clean, 502


def _build_transport_for_target(target: TargetIdentity, *, timeout: float) -> ModbusTransport:
    if target.transport == "tcp":
        host, port = _parse_tcp_endpoint(target.endpoint)
        return TcpModbusTransport(host=host, port=port, timeout=timeout)
    return RtuModbusTransport(port=target.endpoint, timeout=timeout)


def _categorize_sunspec_model(model_id: int) -> str:
    if model_id == 1:
        return "Common"
    if 100 <= model_id <= 199:
        return "Inverter"
    if 200 <= model_id <= 299:
        return "Meter"
    if 300 <= model_id <= 399:
        return "Environmental"
    if 400 <= model_id <= 499:
        return "StringCombiner"
    if 700 <= model_id <= 799:
        return "DER"
    if 800 <= model_id <= 899:
        return "Storage"
    return "SunSpec"


def _word_count_for_probe_type(dtype: str, raw_addr: str = "") -> int:
    clean_dtype = dtype.strip().upper()
    base = clean_dtype.split("_", 1)[0]
    if base == "STRING":
        m = re.fullmatch(r"\d+_(\d+)", raw_addr.strip())
        if m:
            byte_len = int(m.group(1))
            return max(1, (byte_len + 1) // 2)
        return 8
    if base.startswith("STR") and base[3:].isdigit():
        byte_len = int(base[3:])
        return max(1, (byte_len + 1) // 2)
    if base == "RAW":
        m = re.fullmatch(r"\d+_(\d+)", raw_addr.strip())
        if m:
            byte_len = int(m.group(1))
            return max(1, (byte_len + 1) // 2)
        return 1
    if base in _TYPE_WORD_MAP:
        return _TYPE_WORD_MAP[base]
    return _word_count_for_type(clean_dtype, None)


class LiveProber:
    """Read-only-by-default Modbus live prober with target pinning and bounded caching."""

    def __init__(
        self,
        target: TargetIdentity,
        transport: ModbusTransport | None = None,
        allow_writes: bool = False,
        *,
        timeout: float = 2.0,
        max_cache_entries: int = 1024,
    ) -> None:
        if not isinstance(target, TargetIdentity):
            raise TypeError(f"target must be TargetIdentity, got {type(target).__name__}")
        validated_timeout = _validate_timeout(timeout)
        self._target = target
        self._allow_writes = bool(allow_writes)
        self._timeout = validated_timeout
        self._max_cache_entries = _validate_int_bounds(
            max_cache_entries, "max_cache_entries", 1, 100_000
        )
        if transport is None:
            self._transport: ModbusTransport = _build_transport_for_target(
                target, timeout=validated_timeout
            )
            self._owns_transport = True
        else:
            self._transport = transport
            self._owns_transport = False
        self._cache: OrderedDict[tuple[TargetIdentity, int, int, int], tuple[Any, ...]] = (
            OrderedDict()
        )
        self._lock = threading.Lock()

    @property
    def target(self) -> TargetIdentity:
        return self._target

    @property
    def allow_writes(self) -> bool:
        return self._allow_writes

    @property
    def cache_size(self) -> int:
        with self._lock:
            return len(self._cache)

    def clear_cache(self) -> None:
        with self._lock:
            self._cache.clear()

    def close(self) -> None:
        with self._lock:
            self._cache.clear()
        if self._owns_transport:
            self._transport.close()

    def __enter__(self) -> LiveProber:
        return self

    def __exit__(self, *_exc: object) -> None:
        self.close()

    def retarget(
        self,
        new_target: TargetIdentity,
        *,
        transport: ModbusTransport | None = None,
    ) -> None:
        """Switch pinned target and immediately invalidate all cached probe responses."""
        if not isinstance(new_target, TargetIdentity):
            raise TypeError(f"new_target must be TargetIdentity, got {type(new_target).__name__}")
        with self._lock:
            self._cache.clear()
            old_target = self._target
            self._target = new_target
            if transport is not None:
                if self._owns_transport:
                    self._transport.close()
                self._transport = transport
                self._owns_transport = False
            elif self._owns_transport and (
                new_target.transport != old_target.transport
                or new_target.endpoint != old_target.endpoint
            ):
                self._transport.close()
                self._transport = _build_transport_for_target(new_target, timeout=self._timeout)

    def _assert_target_matches(self, target: TargetIdentity | None) -> None:
        if target is not None and target != self._target:
            with self._lock:
                self._cache.clear()
            raise ReadOnlySafetyError(
                f"Target identity mismatch: expected {self._target!r}, got {target!r}.",
                code="E_LIVE_READ_ONLY_VIOLATION",
            )

    def _assert_write_allowed(
        self,
        *,
        target: TargetIdentity | None = None,
        fc: int | None = None,
    ) -> None:
        self._assert_target_matches(target)
        if not self._allow_writes:
            fc_label = f" (FC{fc:02d})" if fc is not None else ""
            raise ReadOnlySafetyError(
                f"Write operation{fc_label} blocked: LiveProber is read-only (allow_writes=False).",
                code="E_LIVE_READ_ONLY_VIOLATION",
            )

    def _cache_get(self, key: tuple[TargetIdentity, int, int, int]) -> list[Any] | None:
        with self._lock:
            val = self._cache.get(key)
            if val is None:
                return None
            self._cache.move_to_end(key)
            return list(val)

    def _cache_put(self, key: tuple[TargetIdentity, int, int, int], values: Sequence[Any]) -> None:
        with self._lock:
            if key[0] != self._target:
                return
            self._cache[key] = tuple(values)
            self._cache.move_to_end(key)
            while len(self._cache) > self._max_cache_entries:
                self._cache.popitem(last=False)

    def read_coils(
        self,
        address: int,
        count: int = 1,
        *,
        use_cache: bool = True,
        target: TargetIdentity | None = None,
    ) -> list[bool]:
        self._assert_target_matches(target)
        addr, cnt = _validate_read_span(address, count)
        key = (self._target, 1, addr, cnt)
        if use_cache:
            cached = self._cache_get(key)
            if cached is not None:
                return [bool(x) for x in cached]
        result = [bool(x) for x in self._transport.read_coils(self._target.unit_id, addr, cnt)]
        if use_cache:
            self._cache_put(key, result)
        return result

    def read_discrete_inputs(
        self,
        address: int,
        count: int = 1,
        *,
        use_cache: bool = True,
        target: TargetIdentity | None = None,
    ) -> list[bool]:
        self._assert_target_matches(target)
        addr, cnt = _validate_read_span(address, count)
        key = (self._target, 2, addr, cnt)
        if use_cache:
            cached = self._cache_get(key)
            if cached is not None:
                return [bool(x) for x in cached]
        result = [
            bool(x) for x in self._transport.read_discrete_inputs(self._target.unit_id, addr, cnt)
        ]
        if use_cache:
            self._cache_put(key, result)
        return result

    def read_holding_registers(
        self,
        address: int,
        count: int = 1,
        *,
        use_cache: bool = True,
        target: TargetIdentity | None = None,
    ) -> list[int]:
        self._assert_target_matches(target)
        addr, cnt = _validate_read_span(address, count)
        key = (self._target, 3, addr, cnt)
        if use_cache:
            cached = self._cache_get(key)
            if cached is not None:
                return [int(x) for x in cached]
        result = [
            int(x) & 0xFFFF
            for x in self._transport.read_holding_registers(self._target.unit_id, addr, cnt)
        ]
        if use_cache:
            self._cache_put(key, result)
        return result

    def read_input_registers(
        self,
        address: int,
        count: int = 1,
        *,
        use_cache: bool = True,
        target: TargetIdentity | None = None,
    ) -> list[int]:
        self._assert_target_matches(target)
        addr, cnt = _validate_read_span(address, count)
        key = (self._target, 4, addr, cnt)
        if use_cache:
            cached = self._cache_get(key)
            if cached is not None:
                return [int(x) for x in cached]
        result = [
            int(x) & 0xFFFF
            for x in self._transport.read_input_registers(self._target.unit_id, addr, cnt)
        ]
        if use_cache:
            self._cache_put(key, result)
        return result

    def read_fc(
        self,
        fc: int,
        address: int,
        count: int = 1,
        *,
        use_cache: bool = True,
        target: TargetIdentity | None = None,
    ) -> list[int]:
        """Dispatch a strictly read-only Modbus function code (FC01..FC04)."""
        self._assert_target_matches(target)
        fc_int = _validate_fc_int(fc)
        if fc_int in _WRITE_FCS:
            raise ReadOnlySafetyError(
                f"Write function code FC{fc_int:02d} blocked by read-only guard.",
                code="E_LIVE_READ_ONLY_VIOLATION",
            )
        if fc_int == 1:
            return [
                int(b) for b in self.read_coils(address, count, use_cache=use_cache, target=target)
            ]
        if fc_int == 2:
            return [
                int(b)
                for b in self.read_discrete_inputs(
                    address, count, use_cache=use_cache, target=target
                )
            ]
        if fc_int == 3:
            return self.read_holding_registers(address, count, use_cache=use_cache, target=target)
        if fc_int == 4:
            return self.read_input_registers(address, count, use_cache=use_cache, target=target)
        raise ValueError(f"Unsupported Modbus read function code: {fc!r}")

    def write_coil(
        self,
        address: int,
        value: bool,
        *,
        target: TargetIdentity | None = None,
    ) -> None:
        self._assert_write_allowed(target=target, fc=5)
        addr = _validate_int_bounds(address, "address", 0, 65535)
        write_fn = getattr(self._transport, "write_coil", None)
        if callable(write_fn):
            write_fn(self._target.unit_id, addr, bool(value))
            return
        raise NotImplementedError("Underlying transport does not implement write_coil (FC05)")

    def write_coils(
        self,
        address: int,
        values: Sequence[bool],
        *,
        target: TargetIdentity | None = None,
    ) -> None:
        self._assert_write_allowed(target=target, fc=15)
        addr = _validate_int_bounds(address, "address", 0, 65535)
        write_fn = getattr(self._transport, "write_coils", None)
        if callable(write_fn):
            write_fn(self._target.unit_id, addr, [bool(v) for v in values])
            return
        raise NotImplementedError("Underlying transport does not implement write_coils (FC15)")

    def write_register(
        self,
        address: int,
        value: int,
        *,
        target: TargetIdentity | None = None,
    ) -> None:
        self._assert_write_allowed(target=target, fc=6)
        addr = _validate_int_bounds(address, "address", 0, 65535)
        val = _validate_int_bounds(value, "value", 0, 0xFFFF)
        self._transport.write_register(self._target.unit_id, addr, val)

    def write_registers(
        self,
        address: int,
        values: Sequence[int],
        *,
        target: TargetIdentity | None = None,
    ) -> None:
        self._assert_write_allowed(target=target, fc=16)
        addr = _validate_int_bounds(address, "address", 0, 65535)
        norm_vals = [_validate_int_bounds(v, "value", 0, 0xFFFF) for v in values]
        write_fn = getattr(self._transport, "write_registers", None)
        if callable(write_fn):
            write_fn(self._target.unit_id, addr, norm_vals)
            return
        raise NotImplementedError("Underlying transport does not implement write_registers (FC16)")

    def execute_fc(
        self,
        fc: int,
        address: int,
        count_or_value: Any,
        *,
        target: TargetIdentity | None = None,
    ) -> Any:
        """Execute a Modbus FC, enforcing the read-only guard on all write FCs."""
        fc_int = _validate_fc_int(fc)
        if fc_int in _WRITE_FCS:
            self._assert_write_allowed(target=target, fc=fc_int)
            if fc_int == 5:
                return self.write_coil(address, bool(count_or_value), target=target)
            if fc_int == 6:
                return self.write_register(address, int(count_or_value), target=target)
            if fc_int == 15:
                return self.write_coils(address, list(count_or_value), target=target)
            if fc_int == 16:
                return self.write_registers(address, list(count_or_value), target=target)
        return self.read_fc(fc_int, address, int(count_or_value), target=target)

    def fingerprint_address_convention(
        self,
        expected_probes: Sequence[AddressProbeSpec | Mapping[str, Any]],
    ) -> AddressFingerprintResult:
        """Probe candidate offset deltas (0, -1, 1) to detect N vs N+1 vs N-1 addressing."""
        if not expected_probes:
            raise ValueError("expected_probes must contain at least one probe specification")

        specs: list[AddressProbeSpec] = []
        for item in expected_probes:
            if isinstance(item, AddressProbeSpec):
                specs.append(item)
            elif isinstance(item, Mapping):
                specs.append(
                    AddressProbeSpec(
                        fc=_validate_fc_int(item["fc"]),
                        address=_validate_int_bounds(item["address"], "address", 0, 65535),
                        dtype=str(item.get("dtype", "U16")),
                        expected_value=item.get("expected_value"),
                        expected_range=item.get("expected_range"),
                        tolerance=float(item.get("tolerance", 1e-3)),
                        label=str(item.get("label", "")),
                    )
                )
            else:
                raise TypeError(f"Unsupported probe spec type: {type(item).__name__}")

        deltas = (0, -1, 1)
        convention_names = {0: "N", -1: "N-1", 1: "N+1"}
        candidate_scores: dict[int, float] = {}
        evidence: list[str] = []

        for delta in deltas:
            total_points = 0.0
            delta_notes: list[str] = []
            for spec in specs:
                spec_fc = _validate_fc_int(spec.fc)
                probe_addr = spec.address + delta
                if not (0 <= probe_addr <= 65535):
                    delta_notes.append(f"fc{spec_fc}@{probe_addr}:out_of_bounds")
                    continue
                if spec_fc in {1, 2}:
                    word_count = 1
                elif spec_fc in {3, 4}:
                    word_count = _word_count_for_probe_type(spec.dtype)
                else:
                    raise ReadOnlySafetyError(
                        f"Probe FC{spec_fc:02d} violates read-only constraint.",
                        code="E_LIVE_READ_ONLY_VIOLATION",
                    )
                if probe_addr + word_count > 65536:
                    delta_notes.append(f"fc{spec_fc}@{probe_addr}:span_overflow")
                    continue
                try:
                    raw = self.read_fc(spec_fc, probe_addr, word_count)
                except (OptionalDependencyError, ReadOnlySafetyError):
                    raise
                except (ModbusProtocolError, RuntimeError, OSError, TimeoutError, EOFError) as exc:
                    delta_notes.append(f"fc{spec_fc}@{probe_addr}:err({exc})")
                    continue

                if spec_fc in {1, 2}:
                    decoded = float(raw[0])
                else:
                    decoded = decode_registers(raw, spec.dtype)

                if not math.isfinite(decoded):
                    delta_notes.append(f"fc{spec.fc}@{probe_addr}:non_finite")
                    continue

                if spec.expected_value is not None:
                    tol = max(spec.tolerance, abs(float(spec.expected_value)) * 1e-4)
                    if abs(decoded - float(spec.expected_value)) <= tol:
                        total_points += 1.0
                        delta_notes.append(f"fc{spec.fc}@{probe_addr}={decoded}:exact")
                    else:
                        total_points += 0.1
                        delta_notes.append(
                            f"fc{spec.fc}@{probe_addr}={decoded}!=expected({spec.expected_value})"
                        )
                elif spec.expected_range is not None:
                    lo, hi = spec.expected_range
                    if lo <= decoded <= hi:
                        total_points += 1.0
                        delta_notes.append(f"fc{spec.fc}@{probe_addr}={decoded}:in_range")
                    else:
                        total_points += 0.1
                        delta_notes.append(f"fc{spec.fc}@{probe_addr}={decoded}:out_of_range")
                else:
                    total_points += 1.0
                    delta_notes.append(f"fc{spec.fc}@{probe_addr}={decoded}:readable")

            score = round(total_points / len(specs), 4)
            candidate_scores[delta] = score
            evidence.append(
                f"delta={delta:+d} ({convention_names[delta]}): score={score:.4f} [{', '.join(delta_notes)}]"
            )

        best_delta = max(deltas, key=lambda d: (candidate_scores[d], -abs(d), -d))
        best_score = candidate_scores[best_delta]
        if best_score <= 0.0:
            return AddressFingerprintResult(
                detected_convention="unknown",
                offset_delta=None,
                confidence=0.0,
                evidence=evidence,
                candidate_scores=candidate_scores,
            )

        other_scores = sorted(
            (candidate_scores[d] for d in deltas if d != best_delta), reverse=True
        )
        second_best = other_scores[0] if other_scores else 0.0
        confidence = round(
            max(0.0, min(1.0, best_score * (1.0 - 0.5 * (second_best / best_score)))), 4
        )
        return AddressFingerprintResult(
            detected_convention=convention_names[best_delta],
            offset_delta=best_delta,
            confidence=confidence,
            evidence=evidence,
            candidate_scores=candidate_scores,
        )

    def fingerprint_endianness(
        self,
        fc: int,
        address: int,
        expected_min: float | None = None,
        expected_max: float | None = None,
        expected_value: float | int | None = None,
        *,
        dtype: str | None = None,
        tolerance: float = 1e-3,
    ) -> EndiannessFingerprintResult:
        """Read 2 or 4 words and evaluate ABCD/CDAB/BADC/DCBA byte orders."""
        fc_int = _validate_fc_int(fc)
        if fc_int in _WRITE_FCS:
            raise ReadOnlySafetyError(
                f"Endianness fingerprint FC{fc_int:02d} blocked by read-only guard.",
                code="E_LIVE_READ_ONLY_VIOLATION",
            )
        if fc_int not in {3, 4}:
            raise ValueError(f"Endianness fingerprinting requires FC 3 or 4, got {fc}")

        if dtype is None:
            resolved_dtype = (
                "U32"
                if isinstance(expected_value, int)
                and not isinstance(expected_value, bool)
                and expected_value == 0x53756E53
                else "F32"
            )
        else:
            resolved_dtype = dtype.strip().upper()
        base_dtype = resolved_dtype.split("_", 1)[0]
        if base_dtype not in {"U32", "I32", "S32", "F32", "U64", "I64", "S64", "F64"}:
            raise ValueError(f"Unsupported multi-word dtype for endianness: {resolved_dtype!r}")

        word_count = _word_count_for_probe_type(base_dtype)
        words = self.read_fc(fc, address, word_count)

        decoded_candidates: dict[str, float | None] = {}
        scores: dict[str, float] = {}
        evidence: list[str] = []

        for order in _VALID_BYTE_ORDERS:
            cand_dtype = f"{base_dtype}{_BYTE_ORDER_SUFFIX[order]}"
            val = decode_registers(words, cand_dtype)
            if not math.isfinite(val):
                decoded_candidates[order] = None
                scores[order] = 0.0
                evidence.append(f"{order}: non-finite")
                continue

            decoded_candidates[order] = val
            score = 0.0
            note = f"val={val}"

            if expected_value is not None:
                exp_f = float(expected_value)
                tol = max(tolerance, abs(exp_f) * 1e-4)
                if abs(val - exp_f) <= tol:
                    score = 1.0
                    note += " (matches expected_value)"
                else:
                    score = 0.0
                    note += f" (expected {exp_f})"
            elif expected_min is not None or expected_max is not None:
                lo = -math.inf if expected_min is None else float(expected_min)
                hi = math.inf if expected_max is None else float(expected_max)
                if lo <= val <= hi:
                    score = 1.0
                    if base_dtype in {"F32", "F64"} and 0.0 < abs(val) < 1e-9:
                        score = 0.6
                        note += " (in range, near-subnormal)"
                    else:
                        note += f" (in [{lo}, {hi}])"
                else:
                    score = 0.0
                    note += f" (outside [{lo}, {hi}])"
            else:
                if base_dtype in {"F32", "F64"}:
                    if val == 0.0 or (1e-6 <= abs(val) <= 1e9):
                        score = 0.75
                        note += " (plausible float magnitude)"
                    else:
                        score = 0.1
                        note += " (implausible float magnitude)"
                else:
                    score = 0.5
                    note += " (finite integer)"

            scores[order] = score
            evidence.append(f"{order}: {note}")

        best_order = max(_VALID_BYTE_ORDERS, key=lambda o: scores[o])
        best_score = scores[best_order]
        if best_score <= 0.0:
            return EndiannessFingerprintResult(
                detected_byte_order=None,
                confidence=0.0,
                decoded_candidates=decoded_candidates,
                evidence=evidence,
            )

        top_matches = sum(1 for o in _VALID_BYTE_ORDERS if scores[o] == best_score)
        confidence = round(best_score / top_matches, 4)
        return EndiannessFingerprintResult(
            detected_byte_order=best_order,
            confidence=confidence,
            decoded_candidates=decoded_candidates,
            evidence=evidence,
        )

    def probe_sunspec(
        self,
        *,
        base_addresses: Sequence[int] = (40000, 40001, 50000),
        fcs: Sequence[int] = (3, 4),
        max_models: int = _MAX_SUNSPEC_MODELS,
    ) -> SunSpecDiscoveryResult:
        """Scan SunSpec base addresses for 0x53756E53 and walk (ModelID, Length) models."""
        max_m = _validate_int_bounds(max_models, "max_models", 1, _MAX_SUNSPEC_MODELS)
        for fc in fcs:
            fc_int = _validate_fc_int(fc)
            if fc_int in _WRITE_FCS:
                raise ReadOnlySafetyError(
                    f"SunSpec scan FC{fc_int:02d} blocked by read-only guard.",
                    code="E_LIVE_READ_ONLY_VIOLATION",
                )
            if fc_int not in {3, 4}:
                raise ValueError(f"SunSpec scan only supports FC 3 or 4, got {fc}")

        scanned: list[int] = []
        for b in base_addresses:
            if isinstance(b, bool) or not isinstance(b, int):
                raise ValueError(f"SunSpec base_address must be an integer, got {b!r}")
            scanned.append(b)
        evidence: list[str] = []

        for base_addr in scanned:
            if not (0 <= base_addr <= 65534):
                evidence.append(f"base={base_addr}: out of bounds")
                continue
            for fc in fcs:
                try:
                    header_words = self.read_fc(fc, base_addr, 2)
                except (OptionalDependencyError, ReadOnlySafetyError):
                    raise
                except (ModbusProtocolError, RuntimeError, OSError, TimeoutError, EOFError) as exc:
                    evidence.append(f"fc{fc}@{base_addr}: read failed ({exc})")
                    continue
                magic = ((header_words[0] & 0xFFFF) << 16) | (header_words[1] & 0xFFFF)
                if magic != 0x53756E53:
                    evidence.append(f"fc{fc}@{base_addr}: magic=0x{magic:08X} != 0x53756E53")
                    continue

                evidence.append(f"fc{fc}@{base_addr}: SunS header matched (0x53756E53)")
                models: list[DiscoveredSunSpecModel] = []
                cursor = base_addr + 2
                terminated = False
                truncated = False
                max_models_reached = False

                for _ in range(max_m):
                    if not (0 <= cursor <= 65534):
                        truncated = True
                        evidence.append(f"cursor={cursor}: out of 0..65535 range")
                        break
                    try:
                        hdr = self.read_fc(fc, cursor, 2)
                    except (OptionalDependencyError, ReadOnlySafetyError):
                        raise
                    except (
                        ModbusProtocolError,
                        RuntimeError,
                        OSError,
                        TimeoutError,
                        EOFError,
                    ) as exc:
                        truncated = True
                        evidence.append(f"cursor={cursor}: header read failed ({exc})")
                        break
                    model_id = hdr[0] & 0xFFFF
                    length = hdr[1] & 0xFFFF
                    if model_id == 0xFFFF:
                        terminated = True
                        evidence.append(f"cursor={cursor}: terminator 0xFFFF (L={length})")
                        break
                    if cursor + 2 + length > 65536:
                        truncated = True
                        evidence.append(f"model={model_id}@{cursor}: span L={length} exceeds 65535")
                        break

                    model_def = get_sunspec_model(model_id)
                    if model_def is not None:
                        if model_id == 1 and length in (65, 66):
                            pts = model_def.get_points(l_common=length)
                        elif (
                            model_def.is_variable_length
                            and model_def.repeating_block_length > 0
                            and length >= model_def.standard_length
                        ):
                            repeats = (
                                length - model_def.standard_length
                            ) // model_def.repeating_block_length
                            pts = model_def.get_points(num_repeats=repeats)
                        else:
                            pts = model_def.get_points()
                        point_symbols = [p.symbol for p in pts if not p.is_pad]
                        m_name = model_def.name
                        m_desc = model_def.description
                        m_known = True
                    else:
                        point_symbols = []
                        m_name = f"Model_{model_id}"
                        m_desc = f"Vendor or unregistered SunSpec model {model_id}"
                        m_known = False

                    models.append(
                        DiscoveredSunSpecModel(
                            model_id=model_id,
                            start_addr=cursor,
                            payload_addr=cursor + 2,
                            length=length,
                            name=m_name,
                            description=m_desc,
                            category=_categorize_sunspec_model(model_id),
                            point_count=len(point_symbols),
                            known_model=m_known,
                            points=point_symbols,
                        )
                    )
                    cursor = cursor + 2 + length
                else:
                    max_models_reached = True
                    truncated = True
                    evidence.append(f"Reached max_models={max_m} safety bound")

                return SunSpecDiscoveryResult(
                    found=True,
                    fc=fc,
                    base_address=base_addr,
                    models=models,
                    terminated=terminated,
                    truncated=truncated,
                    max_models_reached=max_models_reached,
                    scanned_bases=scanned,
                    evidence=evidence,
                )

        return SunSpecDiscoveryResult(
            found=False,
            fc=None,
            base_address=None,
            models=[],
            terminated=False,
            truncated=False,
            max_models_reached=False,
            scanned_bases=scanned,
            evidence=evidence,
        )


def verify_live_definition(
    csv_path: str | Path,
    prober: LiveProber | None = None,
    *,
    target: TargetIdentity | None = None,
    transport: ModbusTransport | None = None,
    max_registers: int = 250,
    timeout: float = 2.0,
    fingerprint: bool = False,
) -> LiveVerifyReport:
    """Verify a WebdynSunPM CSV against a live Modbus target strictly in read-only mode."""
    max_regs = _validate_int_bounds(max_registers, "max_registers", 1, _MAX_TOTAL_COUNT)
    validated_timeout = _validate_timeout(timeout)
    path_obj = Path(csv_path)
    if not path_obj.is_file():
        raise FileNotFoundError(f"Definition file not found: {csv_path}")

    owns_prober = False
    active_prober = prober
    if active_prober is None:
        if target is None:
            raise ValueError("Either prober or target must be provided to verify_live_definition()")
        active_prober = LiveProber(
            target=target,
            transport=transport,
            allow_writes=False,
            timeout=validated_timeout,
        )
        owns_prober = True
    elif target is not None and target != active_prober.target:
        raise ReadOnlySafetyError(
            f"Target identity mismatch: expected {active_prober.target!r}, got {target!r}.",
            code="E_LIVE_READ_ONLY_VIOLATION",
        )

    try:
        text = path_obj.read_text(encoding="utf-8-sig")
        rows = [r for r in csv.reader(text.splitlines(), delimiter=";") if r and any(r)]
        if not rows or len(rows[0]) != 11 or rows[0][0] != "Modbus":
            raise ValueError(f"Invalid WebdynSunPM 11-column header in {csv_path}")

        checks: list[LiveRegisterCheck] = []
        diagnostics: list[str] = []
        probe_candidates: list[AddressProbeSpec] = []
        endian_candidate: tuple[int, int, str] | None = None
        checked_count = 0
        ok_count = 0
        skipped_count = 0
        read_errors = 0
        non_finite_count = 0

        for cols in rows[1 : 1 + max_regs]:
            if len(cols) != 11:
                raise ValueError(f"Expected 11 columns in {csv_path}, got {len(cols)}")
            idx = int(cols[0])
            fc = int(cols[1])
            raw_addr = cols[2].strip()
            dtype = cols[3].strip().upper()
            name = cols[5].strip()
            tag = cols[6].strip()
            coef_a = float(cols[7] or "1")
            coef_b = float(cols[8] or "0")
            unit = cols[9].strip()
            action = int(cols[10] or "0")

            start_addr, bit_offset, bit_width = _parse_sunpm_address(raw_addr, dtype)

            if action == 0:
                skipped_count += 1
                checks.append(
                    LiveRegisterCheck(
                        index=idx,
                        name=name,
                        tag=tag,
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        raw_words=[],
                        value=None,
                        scaled_value=None,
                        unit=unit,
                        status="skipped",
                    )
                )
                continue

            if fc not in _READ_ONLY_FCS:
                read_errors += 1
                checked_count += 1
                checks.append(
                    LiveRegisterCheck(
                        index=idx,
                        name=name,
                        tag=tag,
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        raw_words=[],
                        value=None,
                        scaled_value=None,
                        unit=unit,
                        status="read_error",
                        error=f"Unsafe or unsupported function code FC={fc} in read-only mode",
                    )
                )
                continue

            checked_count += 1
            base_dtype = dtype.split("_", 1)[0]
            is_non_numeric = base_dtype in {
                "STRING",
                "RAW",
                "IP",
                "IPV6",
                "MAC",
            } or base_dtype.startswith("STR")
            word_count = (
                1
                if fc in {1, 2}
                else _word_count_for_type(dtype, bit_width, bit_offset=bit_offset)
                if not is_non_numeric
                else _word_count_for_probe_type(dtype, raw_addr)
            )

            try:
                raw = active_prober.read_fc(fc, start_addr, word_count)
            except (OptionalDependencyError, ReadOnlySafetyError):
                raise
            except (
                ModbusProtocolError,
                RuntimeError,
                OSError,
                TimeoutError,
                ValueError,
                EOFError,
            ) as exc:
                read_errors += 1
                checks.append(
                    LiveRegisterCheck(
                        index=idx,
                        name=name,
                        tag=tag,
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        raw_words=[],
                        value=None,
                        scaled_value=None,
                        unit=unit,
                        status="read_error",
                        error=str(exc),
                    )
                )
                if len(probe_candidates) < 20 and not is_non_numeric:
                    probe_candidates.append(
                        AddressProbeSpec(fc=fc, address=start_addr, dtype=dtype, label=name)
                    )
                continue

            if is_non_numeric:
                ok_count += 1
                checks.append(
                    LiveRegisterCheck(
                        index=idx,
                        name=name,
                        tag=tag,
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        raw_words=raw,
                        value=None,
                        scaled_value=None,
                        unit=unit,
                        status="ok",
                    )
                )
                continue

            if fc in {1, 2}:
                raw_val = float(raw[0])
            else:
                raw_val = decode_registers(raw, dtype, bit_offset=bit_offset, bit_width=bit_width)
            scaled_val = raw_val * coef_a + coef_b

            if not (math.isfinite(raw_val) and math.isfinite(scaled_val)):
                non_finite_count += 1
                if endian_candidate is None and base_dtype in {"F32", "F64"}:
                    endian_candidate = (fc, start_addr, base_dtype)
                checks.append(
                    LiveRegisterCheck(
                        index=idx,
                        name=name,
                        tag=tag,
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        raw_words=raw,
                        value=None,
                        scaled_value=None,
                        unit=unit,
                        status="non_finite",
                        error="Decoded register value is non-finite (NaN/Infinity)",
                    )
                )
                continue

            if len(probe_candidates) < 20 and fc in {3, 4}:
                probe_candidates.append(
                    AddressProbeSpec(
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        label=name,
                    )
                )
            if endian_candidate is None and fc in {3, 4} and base_dtype in {"F32", "F64"}:
                endian_candidate = (fc, start_addr, base_dtype)

            ok_count += 1
            checks.append(
                LiveRegisterCheck(
                    index=idx,
                    name=name,
                    tag=tag,
                    fc=fc,
                    address=start_addr,
                    dtype=dtype,
                    raw_words=raw,
                    value=raw_val,
                    scaled_value=scaled_val,
                    unit=unit,
                    status="ok",
                )
            )

        addr_fp: AddressFingerprintResult | None = None
        endian_fp: EndiannessFingerprintResult | None = None
        if (fingerprint or read_errors > 0) and probe_candidates:
            addr_fp = active_prober.fingerprint_address_convention(probe_candidates)
            if addr_fp.offset_delta not in (None, 0):
                diagnostics.append(
                    f"Detected address skew offset_delta={addr_fp.offset_delta:+d} "
                    f"({addr_fp.detected_convention}, confidence={addr_fp.confidence:.2f})"
                )
        if (fingerprint or non_finite_count > 0) and endian_candidate is not None:
            e_fc, e_addr, e_dtype = endian_candidate
            endian_fp = active_prober.fingerprint_endianness(e_fc, e_addr, dtype=e_dtype)
            if endian_fp.detected_byte_order is not None:
                diagnostics.append(
                    f"Endianness fingerprint at FC{e_fc}@{e_addr} ({e_dtype}): "
                    f"{endian_fp.detected_byte_order} (confidence={endian_fp.confidence:.2f})"
                )

        passed = checked_count > 0 and read_errors == 0 and non_finite_count == 0
        if checked_count == 0:
            diagnostics.append("No active (Action != 0) registers were checked.")

        return LiveVerifyReport(
            csv_path=str(path_obj),
            target=active_prober.target,
            passed=passed,
            checked_count=checked_count,
            ok_count=ok_count,
            skipped_count=skipped_count,
            read_errors=read_errors,
            non_finite_count=non_finite_count,
            checks=checks,
            address_fingerprint=addr_fp,
            endianness_fingerprint=endian_fp,
            diagnostics=diagnostics,
        )
    finally:
        if owns_prober:
            active_prober.close()
