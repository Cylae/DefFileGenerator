"""Pinned target identity and TCP/RTU Modbus transports."""

from __future__ import annotations

import importlib
import math
import socket
import struct
import threading
from collections.abc import Callable
from dataclasses import dataclass
from typing import Any, Literal, Protocol, runtime_checkable

from DefFileGenerator.virtual_lab.live_constants import (
    _MAX_READ_COILS,
    _MAX_READ_REGS,
    _MAX_TOTAL_COUNT,
    _READ_ONLY_FCS,
)
from DefFileGenerator.virtual_lab.live_errors import ModbusProtocolError, OptionalDependencyError
from DefFileGenerator.virtual_lab.modbus_crc import append_crc16, verify_crc16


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
