"""Loopback Modbus TCP equipment simulator and closed-loop CSV/INI pollers."""

from __future__ import annotations

import argparse
import csv
import ipaddress
import json
import math
import re
import socket
import socketserver
import struct
import sys
import tempfile
import threading
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, NamedTuple

from DefFileGenerator.core.protocol_intel import VALID_BYTE_ORDERS, apply_byte_order
from DefFileGenerator.virtual_lab.fault_injection import (
    EXCEPTION_CODES,
    FaultInjector,
    FaultMode,
)

_MAX_READ_REGS = 125
_MAX_READ_BITS = 2000
_SOCKET_TIMEOUT_S = 5.0
_SPLIT64_PREFIX = "# SPLIT64 "
_TYPE_WORDS: dict[str, int] = {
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
_NON_NUMERIC_BASES: frozenset[str] = frozenset({"STRING", "RAW", "IP", "IPV6", "MAC"})


def encode_u16(value: int) -> list[int]:
    """Encode an unsigned 16-bit integer as one Modbus register word."""
    return [int(value) & 0xFFFF]


def encode_i16(value: int) -> list[int]:
    """Encode a signed 16-bit integer as one Modbus register word."""
    return [struct.unpack(">H", struct.pack(">h", int(value)))[0]]


def _pack_words(fmt: str, value: float | int) -> list[int]:
    raw = struct.pack(fmt, value)
    return [struct.unpack(">H", raw[i : i + 2])[0] for i in range(0, len(raw), 2)]


def encode_u32(value: int) -> list[int]:
    """Encode an unsigned 32-bit integer as two big-endian register words."""
    return _pack_words(">I", int(value))


def encode_i32(value: int) -> list[int]:
    """Encode a signed 32-bit integer as two big-endian register words."""
    return _pack_words(">i", int(value))


def encode_f32(value: float) -> list[int]:
    """Encode an IEEE-754 float32 as two big-endian register words."""
    return _pack_words(">f", float(value))


def encode_u64(value: int) -> list[int]:
    """Encode an unsigned 64-bit integer as four big-endian register words."""
    return _pack_words(">Q", int(value))


def encode_i64(value: int) -> list[int]:
    """Encode a signed 64-bit integer as four big-endian register words."""
    return _pack_words(">q", int(value))


def encode_f64(value: float) -> list[int]:
    """Encode an IEEE-754 float64 as four big-endian register words."""
    return _pack_words(">d", float(value))


def encode_string(value: str, byte_len: int | None = None) -> list[int]:
    """Encode an ASCII string into big-endian 16-bit Modbus register words."""
    raw = value.encode("ascii", errors="replace")
    target_len = len(raw) if byte_len is None else max(1, int(byte_len))
    raw = raw[:target_len].ljust(target_len, b"\x00")
    if len(raw) % 2:
        raw += b"\x00"
    return [struct.unpack(">H", raw[i : i + 2])[0] for i in range(0, len(raw), 2)]


def encode_raw(data: bytes | str, byte_len: int | None = None) -> list[int]:
    """Encode raw bytes (or hex string) into big-endian 16-bit Modbus register words."""
    raw = bytes.fromhex(data) if isinstance(data, str) else bytes(data)
    if byte_len is not None:
        target_len = max(2, int(byte_len))
        raw = raw[:target_len].ljust(target_len, b"\x00")
    if len(raw) % 2:
        raw += b"\x00"
    if not raw:
        raw = b"\x00\x00"
    return [struct.unpack(">H", raw[i : i + 2])[0] for i in range(0, len(raw), 2)]


def encode_ip(ip_str: str) -> list[int]:
    """Encode an IPv4 address string into two big-endian 16-bit register words."""
    raw = ipaddress.IPv4Address(ip_str.strip()).packed
    return [struct.unpack(">H", raw[0:2])[0], struct.unpack(">H", raw[2:4])[0]]


def encode_ipv6(ip_str: str) -> list[int]:
    """Encode an IPv6 address string into eight big-endian 16-bit register words."""
    raw = ipaddress.IPv6Address(ip_str.strip()).packed
    return [struct.unpack(">H", raw[i : i + 2])[0] for i in range(0, 16, 2)]


def encode_mac(mac_str: str) -> list[int]:
    """Encode a 6-octet MAC address string into three big-endian 16-bit register words."""
    cleaned = mac_str.strip().replace(":", "").replace("-", "").replace(".", "")
    if len(cleaned) != 12:
        raise ValueError(f"Invalid MAC address: {mac_str!r}")
    raw = bytes.fromhex(cleaned)
    return [struct.unpack(">H", raw[i : i + 2])[0] for i in range(0, 6, 2)]


def _apply_swap_for_encoding(words: Sequence[int], swap_suffix: str) -> list[int]:
    """Apply inverse word/byte swaps so decode_registers(..., dtype_suffix) recovers raw value."""
    out = [int(w) & 0xFFFF for w in words]
    if "B" in swap_suffix:
        out = [((w & 0xFF) << 8) | ((w >> 8) & 0xFF) for w in out]
    if "W" in swap_suffix and len(out) >= 2:
        out = list(reversed(out))
    return out


def _reorder_words(words: Sequence[int], swap_suffix: str) -> bytes:
    ordered = [int(w) & 0xFFFF for w in words]
    if "W" in swap_suffix and len(ordered) >= 2:
        ordered = list(reversed(ordered))
    raw = b"".join(struct.pack(">H", w) for w in ordered)
    if "B" in swap_suffix:
        swapped = bytearray()
        for idx in range(0, len(raw), 2):
            swapped.extend((raw[idx + 1], raw[idx]))
        return bytes(swapped)
    return raw


def _is_non_numeric_type(dtype: str) -> bool:
    base = dtype.strip().upper().split("_", 1)[0]
    return base in _NON_NUMERIC_BASES or (base.startswith("STR") and base[3:].isdigit())


def _parse_sunpm_address_details(
    raw_addr: str, dtype: str = ""
) -> tuple[int, int | None, int | None, int | None]:
    clean = raw_addr.strip()
    base = dtype.strip().upper().split("_", 1)[0]
    bit_match = re.fullmatch(r"(\d+)_(\d+)_(\d+)", clean)
    if bit_match:
        return int(bit_match.group(1)), int(bit_match.group(2)), int(bit_match.group(3)), None
    len_match = re.fullmatch(r"(\d+)_(\d+)", clean)
    if len_match:
        if base in {"U8", "I8"}:
            return int(len_match.group(1)), int(len_match.group(2)), None, None
        return int(len_match.group(1)), None, None, int(len_match.group(2))
    addr = int(clean)
    if base.startswith("STR") and base[3:].isdigit():
        return addr, None, None, int(base[3:])
    if base in {"STRING", "RAW"}:
        return addr, None, None, 2
    if base == "IP":
        return addr, None, None, 4
    if base == "MAC":
        return addr, None, None, 6
    if base == "IPV6":
        return addr, None, None, 16
    return addr, None, None, None


def _parse_sunpm_address(raw_addr: str, dtype: str = "") -> tuple[int, int | None, int | None]:
    addr, bit_offset, bit_width, _byte_len = _parse_sunpm_address_details(raw_addr, dtype)
    return addr, bit_offset, bit_width


def _word_count_for_type(
    dtype: str,
    bit_width: int | None = None,
    byte_len: int | None = None,
    *,
    bit_offset: int | None = None,
) -> int:
    base = dtype.split("_", 1)[0].upper()
    if base == "BITS":
        b_off = bit_offset or 0
        b_wid = 16 if bit_width is None else bit_width
        total_bits = b_off + b_wid
        if total_bits <= 16:
            return 1
        if total_bits <= 32:
            return 2
        return max(1, (total_bits + 15) // 16)
    if base in _TYPE_WORDS:
        return _TYPE_WORDS[base]
    if base in {"STRING", "RAW"}:
        eff_len = 2 if byte_len is None else max(1, int(byte_len))
        return max(1, (eff_len + 1) // 2)
    if base.startswith("STR") and base[3:].isdigit():
        eff_len = int(base[3:]) if byte_len is None else max(1, int(byte_len))
        return max(1, (eff_len + 1) // 2)
    raise ValueError(f"Unsupported simulated register type: {dtype}")


def decode_registers(
    words: Sequence[int],
    dtype: str,
    *,
    bit_offset: int | None = None,
    bit_width: int | None = None,
) -> float:
    """Decode big-endian or swapped Modbus words matching a numeric WebdynSunPM type."""
    upper = dtype.strip().upper()
    parts = upper.split("_", 1)
    base = parts[0]
    swap = parts[1] if len(parts) > 1 else ""
    raw = _reorder_words(words, swap)
    if base == "BITS":
        val = int.from_bytes(raw, "big", signed=False)
        if bit_offset is not None and bit_width is not None:
            mask = (1 << bit_width) - 1
            return float((val >> bit_offset) & mask)
        return float(val)
    if base == "U8":
        if bit_offset not in (None, 0, 1):
            raise ValueError(f"Invalid U8 byte selector: {bit_offset}")
        idx = 0 if bit_offset == 0 else -1
        return float(raw[idx])
    if base == "I8":
        if bit_offset not in (None, 0, 1):
            raise ValueError(f"Invalid I8 byte selector: {bit_offset}")
        idx = 0 if bit_offset == 0 else -1
        byte_slice = raw[0:1] if idx == 0 else raw[-1:]
        return float(struct.unpack(">b", byte_slice)[0])
    if base == "U16":
        return float(struct.unpack(">H", raw)[0])
    if base == "I16":
        return float(struct.unpack(">h", raw)[0])
    if base == "U32":
        return float(struct.unpack(">I", raw)[0])
    if base in {"I32", "S32"}:
        return float(struct.unpack(">i", raw)[0])
    if base == "F32":
        return float(struct.unpack(">f", raw)[0])
    if base == "U64":
        return float(struct.unpack(">Q", raw)[0])
    if base in {"I64", "S64"}:
        return float(struct.unpack(">q", raw)[0])
    if base == "F64":
        return float(struct.unpack(">d", raw)[0])
    raise ValueError(f"Unsupported simulated register type: {dtype}")


def decode_typed_value(
    words: Sequence[int],
    dtype: str,
    *,
    bit_offset: int | None = None,
    bit_width: int | None = None,
    byte_len: int | None = None,
) -> float | str:
    """Decode big-endian or swapped Modbus words for any canonical WebdynSunPM type."""
    upper = dtype.strip().upper()
    base, _, swap = upper.partition("_")
    if base in {"STRING"} or (base.startswith("STR") and base[3:].isdigit()):
        raw = _reorder_words(words, swap)
        if byte_len is not None:
            raw = raw[:byte_len]
        return raw.rstrip(b"\x00").decode("ascii", errors="replace")
    if base == "RAW":
        raw = _reorder_words(words, swap)
        if byte_len is not None:
            raw = raw[:byte_len]
        return raw.hex()
    if base == "IP":
        raw = _reorder_words(words, swap)
        return str(ipaddress.IPv4Address(raw[:4]))
    if base == "IPV6":
        raw = _reorder_words(words, swap)
        return str(ipaddress.IPv6Address(raw[:16]))
    if base == "MAC":
        raw = _reorder_words(words, swap)
        return ":".join(f"{b:02x}" for b in raw[:6])
    return decode_registers(words, dtype, bit_offset=bit_offset, bit_width=bit_width)


@dataclass
class EquipmentUnit:
    """In-memory register and bit banks (FC -> {address: value}) for one Modbus unit ID."""

    unit_id: int
    name: str
    banks: dict[int, dict[int, int]] = field(default_factory=dict)

    def set_words(self, fc: int, start_addr: int, words: Sequence[int]) -> None:
        bank = self.banks.setdefault(fc, {})
        for offset, word in enumerate(words):
            bank[start_addr + offset] = int(word) & 0xFFFF

    def set_bits(self, fc: int, start_addr: int, bits: Sequence[int | bool]) -> None:
        """Populate coil (FC01) or discrete input (FC02) single-bit values."""
        bank = self.banks.setdefault(fc, {})
        for offset, bit in enumerate(bits):
            bank[start_addr + offset] = 1 if bit else 0

    def set_coil(self, addr: int, value: bool | int) -> None:
        """Set one coil (FC01) bit value."""
        self.set_bits(1, addr, [1 if value else 0])

    def set_discrete_input(self, addr: int, value: bool | int) -> None:
        """Set one discrete input (FC02) bit value."""
        self.set_bits(2, addr, [1 if value else 0])


def build_default_lab_units() -> dict[int, EquipmentUnit]:
    """Construct realistic Inverter, Meter, and BESS register banks for closed-loop tests."""
    inverter = EquipmentUnit(unit_id=1, name="SolarInverter")
    inverter.set_words(3, 40001, encode_u16(2))
    inverter.set_words(3, 40002, encode_f32(12345.5))
    inverter.set_words(3, 40004, encode_u64(4295098371))

    # Unit 2 stores 0-based PDU registers (100..103) to verify N vs N+1 address_offset=-1.
    meter = EquipmentUnit(unit_id=2, name="SmartMeter")
    meter.set_words(3, 100, encode_i16(-2))
    meter.set_words(3, 101, encode_f32(230.25))
    meter.set_words(3, 103, encode_u16(23025))

    # Unit 3 models a flagship BESS container (260 cell voltages + 80 temperatures).
    bess = EquipmentUnit(unit_id=3, name="FlagshipBESS")
    for idx in range(260):
        bess.set_words(4, 1000 + idx, encode_u16(3200 + (idx % 15) * 10))
    for idx in range(80):
        bess.set_words(4, 2000 + idx, encode_u16(60 + (idx % 25)))

    return {1: inverter, 2: meter, 3: bess}


def _recv_exact(conn: socket.socket, size: int) -> bytes:
    chunks: list[bytes] = []
    remaining = size
    while remaining > 0:
        chunk = conn.recv(remaining)
        if not chunk:
            raise EOFError("Unexpected EOF while reading Modbus TCP frame")
        chunks.append(chunk)
        remaining -= len(chunk)
    return b"".join(chunks)


def _pack_bits_lsb(bits: Sequence[int]) -> bytes:
    """Pack bit sequence (0/1) into Modbus coil/discrete response bytes (LSB-first per byte)."""
    byte_count = (len(bits) + 7) // 8
    out = bytearray(byte_count)
    for idx, bit in enumerate(bits):
        if bit:
            out[idx // 8] |= 1 << (idx % 8)
    return bytes(out)


def _unpack_bits_lsb(payload: bytes, count: int) -> list[int]:
    """Unpack *count* bits from Modbus FC01/FC02 byte payload (LSB-first per byte)."""
    return [1 if (payload[idx // 8] >> (idx % 8)) & 1 else 0 for idx in range(count)]


class _ModbusTCPServer(socketserver.ThreadingMixIn, socketserver.TCPServer):
    allow_reuse_address = True
    daemon_threads = True

    def __init__(
        self,
        server_address: tuple[str, int],
        units: Mapping[int, EquipmentUnit],
        fault_injector: FaultInjector | None = None,
    ) -> None:
        self.units_lock = threading.Lock()
        self.units = dict(units)
        self.fault_injector = fault_injector
        self.stop_event = threading.Event()
        super().__init__(server_address, _ModbusHandler)


class _ModbusHandler(socketserver.BaseRequestHandler):
    def setup(self) -> None:
        try:
            self.request.setsockopt(socket.IPPROTO_TCP, socket.TCP_NODELAY, 1)
        except OSError:
            pass

    def handle(self) -> None:
        conn = self.request
        conn.settimeout(_SOCKET_TIMEOUT_S)
        server = self.server
        if not isinstance(server, _ModbusTCPServer):
            return
        while not server.stop_event.is_set():
            try:
                mbap = _recv_exact(conn, 7)
            except (EOFError, TimeoutError, OSError):
                return
            trans_id, proto_id, length, unit_id = struct.unpack(">HHHB", mbap)
            if proto_id != 0 or length < 2 or length > 260:
                return
            try:
                pdu = _recv_exact(conn, length - 1)
            except (EOFError, TimeoutError, OSError):
                return
            fc = pdu[0]
            if fc not in {1, 2, 3, 4} or len(pdu) != 5:
                err = struct.pack(">HHHBBB", trans_id, 0, 3, unit_id, fc | 0x80, 0x01)
                conn.sendall(err)
                continue
            start_addr, count = struct.unpack(">HH", pdu[1:5])
            max_count = _MAX_READ_BITS if fc in {1, 2} else _MAX_READ_REGS
            if count < 1 or count > max_count:
                err = struct.pack(">HHHBBB", trans_id, 0, 3, unit_id, fc | 0x80, 0x03)
                conn.sendall(err)
                continue

            injector = server.fault_injector
            fault_rule = (
                injector.evaluate(unit_id, fc, start_addr, count) if injector is not None else None
            )
            fault_mode = fault_rule.mode if fault_rule is not None else FaultMode.NONE

            if fault_mode == FaultMode.TIMEOUT and fault_rule is not None:
                server.stop_event.wait(fault_rule.delay_s)
                if server.stop_event.is_set():
                    return
                if fault_rule.drop_response:
                    continue

            if fault_mode in EXCEPTION_CODES:
                exc_code = EXCEPTION_CODES[fault_mode]
                err = struct.pack(">HHHBBB", trans_id, 0, 3, unit_id, fc | 0x80, exc_code)
                conn.sendall(err)
                continue

            lookup_start = (
                start_addr + 1 if fault_mode == FaultMode.OFFSET_PLUS_ONE_SKEW else start_addr
            )
            if lookup_start + count - 1 > 65535:
                err = struct.pack(">HHHBBB", trans_id, 0, 3, unit_id, fc | 0x80, 0x02)
                conn.sendall(err)
                continue

            with server.units_lock:
                unit = server.units.get(unit_id)
                bank = unit.banks.get(fc) if unit is not None else None
                if bank is None or not all(
                    (lookup_start + offset) in bank for offset in range(count)
                ):
                    missing = True
                    raw_items: list[int] = []
                else:
                    missing = False
                    raw_items = [bank[lookup_start + offset] for offset in range(count)]

            if missing:
                err = struct.pack(">HHHBBB", trans_id, 0, 3, unit_id, fc | 0x80, 0x02)
                conn.sendall(err)
                continue

            if fc in {1, 2}:
                if fault_mode == FaultMode.SENTINEL_NAN:
                    raw_items = [1] * count
                payload = _pack_bits_lsb(raw_items)
                if fault_mode == FaultMode.ENDIAN_SWAP_FAULT:
                    if len(payload) >= 2:
                        payload = payload[::-1]
                    else:
                        payload = bytes([payload[0] ^ 0x01])
            else:
                words = raw_items
                if fault_mode == FaultMode.ENDIAN_SWAP_FAULT:
                    if len(words) >= 2:
                        words = list(reversed(words))
                    else:
                        w = words[0] & 0xFFFF
                        words = [((w & 0xFF) << 8) | ((w >> 8) & 0xFF)]
                elif fault_mode == FaultMode.SENTINEL_NAN:
                    words = ([0x7FC0, 0x0000] * (count // 2)) + ([0xFFFF] if count % 2 else [])
                payload = b"".join(struct.pack(">H", w & 0xFFFF) for w in words)

            resp_tid = (
                (trans_id ^ 0x00FF) & 0xFFFF if fault_mode == FaultMode.TID_MISMATCH else trans_id
            )
            reply = (
                struct.pack(">HHHBBB", resp_tid, 0, 3 + len(payload), unit_id, fc, len(payload))
                + payload
            )
            if fault_mode == FaultMode.TRUNCATED_FRAME:
                cut = 9 if len(reply) > 9 else max(1, len(reply) - 2)
                conn.sendall(reply[:cut])
                return
            conn.sendall(reply)


class VirtualModbusServer:
    """Context-managed loopback Modbus TCP server bound exclusively to 127.0.0.1."""

    def __init__(
        self,
        units: Mapping[int, EquipmentUnit] | None = None,
        port: int = 0,
        *,
        fault_injector: FaultInjector | None = None,
    ) -> None:
        self._units = dict(units) if units is not None else build_default_lab_units()
        self._server = _ModbusTCPServer(
            ("127.0.0.1", port), self._units, fault_injector=fault_injector
        )
        self._thread = threading.Thread(target=self._server.serve_forever, daemon=True)

    @property
    def host(self) -> str:
        return "127.0.0.1"

    @property
    def port(self) -> int:
        return int(self._server.server_address[1])

    @property
    def fault_injector(self) -> FaultInjector | None:
        return self._server.fault_injector

    @fault_injector.setter
    def fault_injector(self, injector: FaultInjector | None) -> None:
        self._server.fault_injector = injector

    def set_units(self, units: Mapping[int, EquipmentUnit]) -> None:
        """Atomically replace all active simulated unit banks on the running server."""
        with self._server.units_lock:
            self._server.units = dict(units)

    def set_unit(self, unit: EquipmentUnit) -> None:
        """Atomically install or replace a single unit bank by unit_id."""
        with self._server.units_lock:
            self._server.units[unit.unit_id] = unit

    def start(self) -> VirtualModbusServer:
        self._thread.start()
        return self

    def stop(self) -> None:
        self._server.stop_event.set()
        self._server.shutdown()
        self._server.server_close()
        self._thread.join(timeout=2.0)

    def __enter__(self) -> VirtualModbusServer:
        return self.start()

    def __exit__(self, *_exc: object) -> None:
        self.stop()


def _open_modbus_socket(host: str, port: int, timeout: float) -> socket.socket:
    sock = socket.create_connection((host, port), timeout=timeout)
    sock.settimeout(timeout)
    try:
        sock.setsockopt(socket.IPPROTO_TCP, socket.TCP_NODELAY, 1)
    except OSError:
        pass
    return sock


def _read_bits_on_sock(
    sock: socket.socket,
    unit_id: int,
    fc: int,
    start_addr: int,
    count: int,
    trans_id: int = 1,
) -> tuple[list[int], int]:
    if fc not in {1, 2}:
        raise ValueError(f"read_bits requires FC01 or FC02, got FC={fc}")
    if count < 1:
        raise ValueError(f"Bit count must be positive, got {count}")
    result: list[int] = []
    remaining = count
    cursor = start_addr
    tid = trans_id
    while remaining > 0:
        chunk = min(remaining, _MAX_READ_BITS)
        wire_tid = tid & 0xFFFF
        frame = struct.pack(">HHHBBHH", wire_tid, 0, 6, unit_id, fc, cursor, chunk)
        sock.sendall(frame)
        header = _recv_exact(sock, 8)
        r_tid, r_proto, r_len, r_uid, r_fc = struct.unpack(">HHHBB", header)
        if r_tid != wire_tid:
            raise RuntimeError(f"Transaction ID mismatch: {r_tid} != {wire_tid}")
        if r_proto != 0:
            raise RuntimeError(f"Protocol ID mismatch: {r_proto} != 0")
        if r_uid != unit_id:
            raise RuntimeError(f"Unit ID mismatch: {r_uid} != {unit_id}")
        if r_fc == (fc | 0x80):
            exc_code = _recv_exact(sock, 1)[0]
            raise RuntimeError(f"Modbus exception FC={fc} addr={cursor}: code={exc_code}")
        if r_fc != fc:
            raise RuntimeError(f"Function code mismatch: {r_fc} != {fc}")
        byte_count = _recv_exact(sock, 1)[0]
        expected_bytes = (chunk + 7) // 8
        if r_len != byte_count + 3 or byte_count != expected_bytes:
            raise RuntimeError("Unexpected Modbus TCP bit payload length")
        payload = _recv_exact(sock, byte_count)
        result.extend(_unpack_bits_lsb(payload, chunk))
        cursor += chunk
        remaining -= chunk
        tid += 1
    return result, tid


def _read_registers_on_sock(
    sock: socket.socket,
    unit_id: int,
    fc: int,
    start_addr: int,
    count: int,
    trans_id: int = 1,
) -> tuple[list[int], int]:
    if count < 1:
        raise ValueError(f"Register count must be positive, got {count}")
    result: list[int] = []
    remaining = count
    cursor = start_addr
    tid = trans_id
    while remaining > 0:
        chunk = min(remaining, _MAX_READ_REGS)
        wire_tid = tid & 0xFFFF
        frame = struct.pack(">HHHBBHH", wire_tid, 0, 6, unit_id, fc, cursor, chunk)
        sock.sendall(frame)
        header = _recv_exact(sock, 8)
        r_tid, r_proto, r_len, r_uid, r_fc = struct.unpack(">HHHBB", header)
        if r_tid != wire_tid:
            raise RuntimeError(f"Transaction ID mismatch: {r_tid} != {wire_tid}")
        if r_proto != 0:
            raise RuntimeError(f"Protocol ID mismatch: {r_proto} != 0")
        if r_uid != unit_id:
            raise RuntimeError(f"Unit ID mismatch: {r_uid} != {unit_id}")
        if r_fc == (fc | 0x80):
            exc_code = _recv_exact(sock, 1)[0]
            raise RuntimeError(f"Modbus exception FC={fc} addr={cursor}: code={exc_code}")
        if r_fc != fc:
            raise RuntimeError(f"Function code mismatch: {r_fc} != {fc}")
        byte_count = _recv_exact(sock, 1)[0]
        if r_len != byte_count + 3 or byte_count != chunk * 2:
            raise RuntimeError("Unexpected Modbus TCP payload length")
        payload = _recv_exact(sock, byte_count)
        result.extend(struct.unpack(">H", payload[i : i + 2])[0] for i in range(0, byte_count, 2))
        cursor += chunk
        remaining -= chunk
        tid += 1
    return result, tid


def read_bits(
    host: str,
    port: int,
    unit_id: int,
    fc: int,
    start_addr: int,
    count: int,
    timeout: float = 2.0,
) -> list[int]:
    """Query FC01/FC02 single-bit coils or discrete inputs, chunking at 2000 bits."""
    if count < 1:
        raise ValueError(f"Bit count must be positive, got {count}")
    with _open_modbus_socket(host, port, timeout) as sock:
        bits, _ = _read_bits_on_sock(sock, unit_id, fc, start_addr, count)
        return bits


def read_coils(
    host: str,
    port: int,
    unit_id: int,
    start_addr: int,
    count: int,
    timeout: float = 2.0,
) -> list[int]:
    """Query FC01 coils from a Modbus TCP server."""
    return read_bits(host, port, unit_id, 1, start_addr, count, timeout=timeout)


def read_discrete_inputs(
    host: str,
    port: int,
    unit_id: int,
    start_addr: int,
    count: int,
    timeout: float = 2.0,
) -> list[int]:
    """Query FC02 discrete inputs from a Modbus TCP server."""
    return read_bits(host, port, unit_id, 2, start_addr, count, timeout=timeout)


def read_registers(
    host: str,
    port: int,
    unit_id: int,
    fc: int,
    start_addr: int,
    count: int,
    timeout: float = 2.0,
) -> list[int]:
    """Query FC03/FC04 registers from a Modbus TCP server, chunking reads at 125 words."""
    if count < 1:
        raise ValueError(f"Register count must be positive, got {count}")
    with _open_modbus_socket(host, port, timeout) as sock:
        regs, _ = _read_registers_on_sock(sock, unit_id, fc, start_addr, count)
        return regs


def _sunpm_dtype(cols: Sequence[str]) -> str:
    dtype = cols[3].strip().upper()
    order = cols[4].strip().upper()
    if order in VALID_BYTE_ORDERS:
        return apply_byte_order(dtype, order, override=False)
    return dtype


def poll_sunpm_csv(
    csv_path: Path,
    host: str,
    port: int,
    unit_id: int = 1,
    timeout: float = 2.0,
    *,
    skip_non_numeric: bool = False,
    max_registers: int | None = None,
) -> dict[str, float | str]:
    """Poll live Modbus TCP values (FC01-FC04, all types) from a generated WebdynSunPM CSV."""
    text = csv_path.read_text(encoding="utf-8-sig")
    rows = [r for r in csv.reader(text.splitlines(), delimiter=";") if r and any(r)]
    if not rows or rows[0][0] != "Modbus":
        raise ValueError(f"Invalid WebdynSunPM header in {csv_path}")
    values: dict[str, float | str] = {}
    data_rows = rows[1 : 1 + max_registers] if max_registers is not None else rows[1:]

    active_items: list[
        tuple[int, str, str, float, float, int, int | None, int | None, int | None]
    ] = []
    for row_num, cols in enumerate(data_rows, start=2):
        if len(cols) != 11:
            raise ValueError(f"Row {row_num}: expected 11 columns, got {len(cols)}")
        action = int(cols[10] or "0")
        if action == 0:
            continue
        fc = int(cols[1])
        dtype = _sunpm_dtype(cols)
        if skip_non_numeric and (fc not in {3, 4} or _is_non_numeric_type(dtype)):
            continue
        label = cols[5].strip()
        coeff = float(cols[7] or "1")
        offset = float(cols[8] or "0")
        start_addr, bit_offset, bit_width, byte_len = _parse_sunpm_address_details(cols[2], dtype)
        active_items.append(
            (fc, dtype, label, coeff, offset, start_addr, bit_offset, bit_width, byte_len)
        )

    if not active_items:
        return values

    with _open_modbus_socket(host, port, timeout) as sock:
        trans_id = 1
        for (
            fc,
            dtype,
            label,
            coeff,
            offset,
            start_addr,
            bit_offset,
            bit_width,
            byte_len,
        ) in active_items:
            if fc in {1, 2}:
                bits, trans_id = _read_bits_on_sock(sock, unit_id, fc, start_addr, 1, trans_id)
                values[label] = float(bits[0]) * coeff + offset
                continue
            word_count = _word_count_for_type(dtype, bit_width, byte_len, bit_offset=bit_offset)
            words, trans_id = _read_registers_on_sock(
                sock, unit_id, fc, start_addr, word_count, trans_id
            )
            decoded = decode_typed_value(
                words,
                dtype,
                bit_offset=bit_offset,
                bit_width=bit_width,
                byte_len=byte_len,
            )
            if isinstance(decoded, str):
                values[label] = decoded
            else:
                values[label] = decoded * coeff + offset
    return values


def _decode_ini_variable(words: Sequence[int], var_type: int, var_signed: int) -> float:
    if var_type == 1:
        return float(words[0] & 0xFFFF)
    if var_type == 2:
        return decode_registers(words[:1], "I8" if var_signed == 1 else "U8")
    if var_type == 3:
        return decode_registers(words[:1], "I16" if var_signed == 1 else "U16")
    if var_type == 4:
        return decode_registers(words[:1], "I16_B" if var_signed == 1 else "U16_B")
    if var_type == 5:
        return decode_registers(words[:2], "I32" if var_signed == 1 else "U32")
    if var_type == 6:
        return decode_registers(words[:2], "I32_W" if var_signed == 1 else "U32_W")
    if var_type == 7:
        return decode_registers(words[:2], "F32")
    if var_type == 8:
        return decode_registers(words[:2], "F32_W")
    raise ValueError(f"Unsupported WebdynSun INI varType={var_type}")


def poll_webdynsun_ini(
    ini_path: Path,
    host: str,
    port: int,
    unit_id: int = 1,
    timeout: float = 2.0,
    *,
    skip_non_numeric: bool = False,
) -> dict[str, float]:
    """Poll live Modbus TCP registers (FC01-FC04) described by a generated WebdynSun Classic .ini."""
    text = ini_path.read_text(encoding="utf-8")
    requests_by_id: dict[int, tuple[int, int, int]] = {}
    section = ""
    raw_vars: list[list[str]] = []
    split_notes: list[dict[str, Any]] = []

    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith(_SPLIT64_PREFIX):
            split_notes.append(json.loads(stripped[len(_SPLIT64_PREFIX) :]))
            continue
        if stripped.startswith("Modbus_RequestsTables={"):
            section = "req"
            continue
        if stripped.startswith("Modbus_VariablesTables={"):
            section = "var"
            continue
        if stripped == "}":
            section = ""
            continue
        if section == "req":
            cols = stripped.split(";")
            if cols[0].isdigit():
                requests_by_id[int(cols[0])] = (int(cols[2]), int(cols[4]), int(cols[5]))
        elif section == "var":
            cols = stripped.split(";")
            if cols[0].isdigit():
                raw_vars.append(cols)

    active_vars: list[list[str]] = []
    needed_req_ids: set[int] = set()
    for cols in raw_vars:
        action = int(cols[11] or "0")
        if action == 0:
            continue
        var_type = int(cols[3])
        if skip_non_numeric and var_type not in {1, 2, 3, 4, 5, 6, 7, 8}:
            continue
        req_id = int(cols[1])
        req_meta = requests_by_id.get(req_id)
        if req_meta is None:
            continue
        if req_meta[0] not in {1, 2, 3, 4}:
            continue
        if skip_non_numeric and req_meta[0] not in {3, 4}:
            continue
        active_vars.append(cols)
        needed_req_ids.add(req_id)

    req_buffers: dict[int, list[int]] = {}
    if needed_req_ids:
        with _open_modbus_socket(host, port, timeout) as sock:
            trans_id = 1
            for req_id in sorted(needed_req_ids):
                fc, start_addr, reg_count = requests_by_id[req_id]
                if fc in {1, 2}:
                    req_buffers[req_id], trans_id = _read_bits_on_sock(
                        sock, unit_id, fc, start_addr, reg_count, trans_id
                    )
                else:
                    req_buffers[req_id], trans_id = _read_registers_on_sock(
                        sock, unit_id, fc, start_addr, reg_count, trans_id
                    )

    values: dict[str, float] = {}
    for cols in active_vars:
        req_id = int(cols[1])
        fc = requests_by_id[req_id][0]
        name = cols[2]
        var_type = int(cols[3])
        var_signed = int(cols[4])
        pos = int(cols[5]) - 1
        coeff_a = float(cols[8] or "1")
        coeff_b = float(cols[9] or "0")
        if fc in {1, 2}:
            bit_val = req_buffers[req_id][pos]
            values[name] = float(bit_val) * coeff_a + coeff_b
            continue
        if var_type not in {1, 2, 3, 4, 5, 6, 7, 8}:
            continue
        width = 1 if var_type in {1, 2, 3, 4} else 2
        buf = req_buffers[req_id][pos : pos + width]
        values[name] = _decode_ini_variable(buf, var_type, var_signed) * coeff_a + coeff_b

    from DefFileGenerator.webdynsun_ini import reassemble_split_value

    for note in split_notes:
        if str(note.get("action", "4")) == "0":
            continue
        hi = int(values[note["high"]])
        lo = int(values[note["low"]])
        raw64 = reassemble_split_value(note, {note["high"]: hi, note["low"]: lo})
        factor = float(note.get("factor", "1") or "1")
        offset = float(note.get("offset", "0") or "0")
        values[note["name"]] = raw64 * factor + offset

    return values


def _encode_synthetic_raw(
    base_dtype: str,
    idx: int,
    bit_offset: int | None,
    bit_width: int | None,
    byte_len: int | None = None,
) -> tuple[float | str, list[int]]:
    if base_dtype == "U16":
        val = float(1000 + (idx % 50000))
        return val, encode_u16(int(val))
    if base_dtype == "I16":
        val = float(-(100 + (idx % 30000)))
        return val, encode_i16(int(val))
    if base_dtype == "U32":
        val = float(70000 + idx * 13)
        return val, encode_u32(int(val))
    if base_dtype in {"I32", "S32"}:
        val = float(-(70000 + idx * 13))
        return val, encode_i32(int(val))
    if base_dtype == "F32":
        val = float(round(123.5 + (idx % 1000) * 0.25, 2))
        return val, encode_f32(val)
    if base_dtype == "U64":
        val = float((1 << 33) + idx * 17)
        return val, encode_u64(int(val))
    if base_dtype in {"I64", "S64"}:
        val = float(-((1 << 33) + idx * 17))
        return val, encode_i64(int(val))
    if base_dtype == "F64":
        val = float(123456.75 + (idx % 1000) * 0.125)
        return val, encode_f64(val)
    if base_dtype == "BITS":
        b_off = bit_offset or 0
        b_wid = bit_width or 16
        total_bits = b_off + b_wid
        if b_wid >= 32:
            raw_slice = (0xA5A50000 + idx) & 0xFFFFFFFF
        else:
            mask = (1 << min(b_wid, 8)) - 1
            raw_slice = (idx % mask) + 1 if mask > 1 else 1
            raw_slice &= (1 << b_wid) - 1
        shifted = raw_slice << b_off
        if total_bits <= 16:
            return float(raw_slice), encode_u16(shifted & 0xFFFF)
        return float(raw_slice), encode_u32(shifted & 0xFFFFFFFF)
    if base_dtype == "U8":
        raw_b = 42 + (idx % 100)
        word = (raw_b << 8) if bit_offset == 0 else raw_b
        return float(raw_b), encode_u16(word)
    if base_dtype == "I8":
        raw_s = -(20 + (idx % 50))
        u_b = raw_s & 0xFF
        word = (u_b << 8) if bit_offset == 0 else u_b
        return float(raw_s), encode_u16(word)
    if base_dtype == "STRING" or (base_dtype.startswith("STR") and base_dtype[3:].isdigit()):
        eff_len = (
            int(base_dtype[3:])
            if (base_dtype.startswith("STR") and base_dtype[3:].isdigit() and byte_len is None)
            else (2 if byte_len is None else max(1, byte_len))
        )
        prefix = f"DFG_{idx:04d}_"
        text = (prefix * ((eff_len // len(prefix)) + 1))[:eff_len]
        return text, encode_string(text, eff_len)
    if base_dtype == "RAW":
        logical_len = 2 if byte_len is None else max(1, byte_len)
        raw_bytes = bytes(((idx * 17 + pos * 31) & 0xFF) for pos in range(logical_len))
        return raw_bytes.hex(), encode_raw(raw_bytes, logical_len)
    if base_dtype == "IP":
        ip_str = f"10.{(idx >> 8) & 0xFF}.{idx & 0xFF}.{(idx % 250) + 1}"
        return ip_str, encode_ip(ip_str)
    if base_dtype == "IPV6":
        ip6_str = str(ipaddress.IPv6Address((0xFD00 << 112) | idx))
        return ip6_str, encode_ipv6(ip6_str)
    if base_dtype == "MAC":
        mac_str = ":".join(
            f"{octet:02x}"
            for octet in (0x02, 0x00, 0xDF, (idx >> 8) & 0xFF, idx & 0xFF, (idx * 7) & 0xFF)
        )
        return mac_str, encode_mac(mac_str)
    raise ValueError(f"Unsupported type for loopback verification: {base_dtype}")


def _wire_word_masks(
    base_dtype: str,
    swap_suffix: str,
    word_count: int,
    bit_offset: int | None,
    bit_width: int | None,
) -> list[int]:
    if base_dtype == "BITS":
        b_off = bit_offset or 0
        b_wid = bit_width or 16
        mask = ((1 << b_wid) - 1) << b_off
        if word_count == 1:
            return _apply_swap_for_encoding([mask & 0xFFFF], swap_suffix)
        lo_mask = mask & 0xFFFF
        hi_mask = (mask >> 16) & 0xFFFF
        return _apply_swap_for_encoding([hi_mask, lo_mask], swap_suffix)
    if base_dtype in {"U8", "I8"}:
        mask = 0xFF00 if bit_offset == 0 else 0x00FF
        return _apply_swap_for_encoding([mask], swap_suffix)
    return [0xFFFF] * word_count


class SynthesizedUnit(NamedTuple):
    """Result of synthesizing a loopback EquipmentUnit from a WebdynSunPM CSV (+ optional INI)."""

    unit: EquipmentUnit
    expected_values: dict[str, float | str]
    bit_slice_labels: set[str]
    skipped_count: int


def build_unit_from_csv(
    csv_path: Path,
    ini_path: Path | None = None,
    *,
    unit_id: int = 1,
    max_registers: int | None = None,
    skip_non_numeric: bool = False,
) -> SynthesizedUnit:
    """Synthesize a loopback EquipmentUnit and expected decoded signals from a SunPM CSV."""
    text = csv_path.read_text(encoding="utf-8-sig")
    rows = [r for r in csv.reader(text.splitlines(), delimiter=";") if r and any(r)]
    if not rows or rows[0][0] != "Modbus":
        raise ValueError(f"Invalid WebdynSunPM header in {csv_path}")

    unit = EquipmentUnit(unit_id=unit_id, name=f"LoopbackDUT_{csv_path.stem}")
    claimed_bits: dict[tuple[int, int], int] = {}
    expected_values: dict[str, float | str] = {}
    bit_slice_labels: set[str] = set()
    skipped_count = 0

    data_rows = rows[1 : 1 + max_registers] if max_registers is not None else rows[1:]
    for idx, cols in enumerate(data_rows, start=1):
        if len(cols) != 11:
            continue
        action = int(cols[10] or "0")
        if action == 0:
            continue
        fc = int(cols[1])
        dtype = _sunpm_dtype(cols)
        if skip_non_numeric and (fc not in {3, 4} or _is_non_numeric_type(dtype)):
            continue
        base_dtype, _, swap_suffix = dtype.partition("_")
        label = cols[5].strip()
        coeff = float(cols[7] or "1")
        offset = float(cols[8] or "0")
        start_addr, bit_offset, bit_width, byte_len = _parse_sunpm_address_details(cols[2], dtype)

        if fc in {1, 2}:
            slot = (fc, start_addr)
            if claimed_bits.get(slot, 0) != 0:
                skipped_count += 1
                if label in expected_values and start_addr in unit.banks.get(fc, {}):
                    bit_val = float(unit.banks[fc][start_addr])
                    expected_values[label] = bit_val * coeff + offset
                continue
            claimed_bits[slot] = 0x1
            bit_val_int = idx % 2
            unit.set_bits(fc, start_addr, [bit_val_int])
            expected_values[label] = float(bit_val_int) * coeff + offset
            continue

        word_count = _word_count_for_type(dtype, bit_width, byte_len, bit_offset=bit_offset)
        slots = [(fc, start_addr + w) for w in range(word_count)]
        masks = _wire_word_masks(base_dtype, swap_suffix, word_count, bit_offset, bit_width)
        conflict = any(
            (claimed_bits.get(slot, 0) & mask) != 0 for slot, mask in zip(slots, masks, strict=True)
        )
        if conflict:
            skipped_count += 1
            if label in expected_values:
                bank = unit.banks.get(fc, {})
                if all(start_addr + w in bank for w in range(word_count)):
                    existing_words = [bank[start_addr + w] for w in range(word_count)]
                    decoded = decode_typed_value(
                        existing_words,
                        dtype,
                        bit_offset=bit_offset,
                        bit_width=bit_width,
                        byte_len=byte_len,
                    )
                    if isinstance(decoded, str):
                        expected_values[label] = decoded
                    else:
                        scaled = decoded * coeff + offset
                        if math.isfinite(scaled):
                            expected_values[label] = scaled
                        else:
                            expected_values.pop(label, None)
                else:
                    expected_values.pop(label, None)
                if (base_dtype == "BITS" and not (bit_offset == 0 and bit_width == 16)) or (
                    base_dtype in {"U8", "I8"} and bit_offset == 0
                ):
                    bit_slice_labels.add(label)
            continue

        raw_val, be_words = _encode_synthetic_raw(
            base_dtype, idx, bit_offset, bit_width, byte_len=byte_len
        )
        wire_words = _apply_swap_for_encoding(be_words, swap_suffix)
        bank = unit.banks.setdefault(fc, {})
        for slot, mask, w_val in zip(slots, masks, wire_words, strict=True):
            claimed_bits[slot] = claimed_bits.get(slot, 0) | mask
            bank[slot[1]] = (bank.get(slot[1], 0) & (~mask & 0xFFFF)) | (w_val & mask)

        if isinstance(raw_val, str):
            expected_values[label] = raw_val
        else:
            expected_values[label] = raw_val * coeff + offset

        if (base_dtype == "BITS" and not (bit_offset == 0 and bit_width == 16)) or (
            base_dtype in {"U8", "I8"} and bit_offset == 0
        ):
            bit_slice_labels.add(label)

    if ini_path is not None and ini_path.is_file():
        ini_text = ini_path.read_text(encoding="utf-8")
        section = ""
        for line in ini_text.splitlines():
            s = line.strip()
            if s == "Modbus_RequestsTables={":
                section = "req"
            elif s == "}":
                section = ""
            elif section == "req" and s and s[0].isdigit():
                r_cols = s.split(";")
                if len(r_cols) == 10:
                    r_fc = int(r_cols[2])
                    r_start = int(r_cols[4])
                    r_nb = int(r_cols[5])
                    if r_fc in {1, 2, 3, 4}:
                        bank = unit.banks.setdefault(r_fc, {})
                        for addr in range(r_start, r_start + r_nb):
                            bank.setdefault(addr, 0)

    return SynthesizedUnit(
        unit=unit,
        expected_values=expected_values,
        bit_slice_labels=bit_slice_labels,
        skipped_count=skipped_count,
    )


def _values_match(actual: float | str, expected: float | str) -> bool:
    if isinstance(expected, str):
        return isinstance(actual, str) and actual == expected
    if not isinstance(actual, (int, float)):
        return False
    tol = max(1e-3, abs(expected) * 1e-4)
    return math.isfinite(actual) and abs(actual - expected) <= tol


def verify_definition_loopback(
    csv_path: Path,
    ini_path: Path | None = None,
    *,
    max_registers: int | None = 250,
    skip_non_numeric: bool = True,
    server: VirtualModbusServer | None = None,
    unit_id: int = 1,
) -> dict[str, Any]:
    """Verify CSV (and optional INI) round-trip values against a loopback VirtualModbusServer."""
    synth = build_unit_from_csv(
        csv_path,
        ini_path=ini_path,
        unit_id=unit_id,
        max_registers=max_registers,
        skip_non_numeric=skip_non_numeric,
    )
    expected_csv = synth.expected_values

    csv_text_all = csv_path.read_text(encoding="utf-8-sig")
    csv_rows_all = [r for r in csv.reader(csv_text_all.splitlines(), delimiter=";") if r and any(r)]
    data_rows_slice = (
        csv_rows_all[1 : 1 + max_registers] if max_registers is not None else csv_rows_all[1:]
    )
    from DefFileGenerator.webdynsun_ini import sanitize_ini_field

    ini_label_by_csv_label: dict[str, str] = {}
    for row_num, cols in enumerate(data_rows_slice, start=1):
        if len(cols) == 11:
            raw_label = cols[5].strip()
            ini_label_by_csv_label[raw_label] = sanitize_ini_field(cols[5]) or f"Var_{row_num}"
    skipped_non_numeric = (
        sum(
            1
            for cols in data_rows_slice
            if len(cols) == 11
            and int(cols[10] or "0") != 0
            and (int(cols[1]) not in {3, 4} or _is_non_numeric_type(cols[3].strip().upper()))
        )
        if skip_non_numeric
        else 0
    )

    # In WebdynSun Classic .ini without split_64bit=True, 64-bit CSV rows are omitted.
    # If an earlier <=32-bit row shares the same Name, polled_ini holds that earlier value.
    ini_fallback_expected: dict[str, float] = {}
    if ini_path is not None and ini_path.is_file():
        ini_text = ini_path.read_text(encoding="utf-8")
        split_names: set[str] = set()
        for line in ini_text.splitlines():
            if line.startswith(_SPLIT64_PREFIX):
                try:
                    note = json.loads(line[len(_SPLIT64_PREFIX) :])
                    if isinstance(note, dict) and isinstance(note.get("name"), str):
                        split_names.add(note["name"])
                except ValueError:
                    pass
        last_non64_by_label: dict[str, float] = {}
        final_is_unsplit64: set[str] = set()
        bank_u = synth.unit.banks
        for cols in data_rows_slice:
            if len(cols) != 11 or int(cols[10] or "0") == 0:
                continue
            fc = int(cols[1])
            dtype = _sunpm_dtype(cols)
            base = dtype.split("_", 1)[0]
            label = cols[5].strip()
            ini_label = ini_label_by_csv_label.get(label, label)
            coeff = float(cols[7] or "1")
            offset = float(cols[8] or "0")
            if base in {"U64", "I64", "S64", "F64"} and ini_label not in split_names:
                final_is_unsplit64.add(label)
                continue
            final_is_unsplit64.discard(label)
            if skip_non_numeric and fc not in {3, 4}:
                continue
            if _is_non_numeric_type(dtype):
                continue
            start_addr, bit_offset, bit_width, byte_len = _parse_sunpm_address_details(
                cols[2], dtype
            )
            if fc in {1, 2}:
                if start_addr in bank_u.get(fc, {}):
                    last_non64_by_label[label] = float(bank_u[fc][start_addr]) * coeff + offset
            else:
                wc = _word_count_for_type(dtype, bit_width, byte_len, bit_offset=bit_offset)
                b = bank_u.get(fc, {})
                if all(start_addr + w in b for w in range(wc)):
                    words = [b[start_addr + w] for w in range(wc)]
                    val = decode_registers(words, dtype, bit_offset=bit_offset, bit_width=bit_width)
                    scaled = val * coeff + offset
                    if math.isfinite(scaled):
                        last_non64_by_label[label] = scaled
        for lbl in final_is_unsplit64:
            if lbl in last_non64_by_label:
                ini_fallback_expected[lbl] = last_non64_by_label[lbl]
        unsplit64_only_labels = final_is_unsplit64 - set(ini_fallback_expected)
    else:
        unsplit64_only_labels = set()

    mismatches: list[str] = []
    ini_signals_verified = 0

    def _run_against(srv: VirtualModbusServer) -> None:
        nonlocal ini_signals_verified
        polled_csv = poll_sunpm_csv(
            csv_path,
            srv.host,
            srv.port,
            unit_id=unit_id,
            skip_non_numeric=skip_non_numeric,
            max_registers=max_registers,
        )
        for label, expected in expected_csv.items():
            if label not in polled_csv:
                mismatches.append(f"CSV missing signal {label!r}")
                continue
            actual = polled_csv[label]
            if not _values_match(actual, expected):
                mismatches.append(f"CSV {label}: expected {expected!r}, got {actual!r}")

        if ini_path is not None and ini_path.is_file():
            polled_ini = poll_webdynsun_ini(
                ini_path,
                srv.host,
                srv.port,
                unit_id=unit_id,
                skip_non_numeric=skip_non_numeric,
            )
            has_ini_expected = any(
                not isinstance(v, str) and lbl not in unsplit64_only_labels
                for lbl, v in expected_csv.items()
            )
            if has_ini_expected and not polled_ini:
                mismatches.append("INI polling returned 0 signals")
            for label, expected in expected_csv.items():
                if isinstance(expected, str) or label in unsplit64_only_labels:
                    continue
                ini_label = ini_label_by_csv_label.get(label, label)
                if ini_label not in polled_ini:
                    mismatches.append(f"INI missing expected signal {label!r}")
                    continue
                if label not in synth.bit_slice_labels:
                    ini_signals_verified += 1
                    ini_exp: float = ini_fallback_expected.get(label, expected)
                    actual = polled_ini[ini_label]
                    if not _values_match(actual, ini_exp):
                        mismatches.append(f"INI {label}: expected {ini_exp!r}, got {actual!r}")

    if server is None:
        with VirtualModbusServer({unit_id: synth.unit}) as owned_server:
            _run_against(owned_server)
    else:
        server.set_units({unit_id: synth.unit})
        _run_against(server)

    return {
        "passed": len(mismatches) == 0,
        "csv_signals_verified": len(expected_csv),
        "ini_signals_verified": ini_signals_verified,
        "skipped_non_numeric": skipped_non_numeric,
        "skipped_count": synth.skipped_count,
        "mismatches": mismatches[:25],
    }


def _assert_close(actual: float | str, expected: float, label: str, tol: float = 1e-3) -> None:
    if (
        not isinstance(actual, (int, float))
        or not math.isfinite(actual)
        or abs(actual - expected) > tol
    ):
        raise AssertionError(f"{label}: expected {expected}, got {actual!r}")


def run_self_test() -> dict[str, Any]:
    """Run closed-loop CSV and INI verification against all three simulated equipment units."""
    from DefFileGenerator.def_gen import GeneratorConfig, run_generator
    from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

    with (
        tempfile.TemporaryDirectory(prefix="dfg_vlab_") as tmp_dir,
        VirtualModbusServer(build_default_lab_units()) as server,
    ):
        tmp = Path(tmp_dir)
        inv_csv = tmp / "inverter.csv"
        inv_rows = [
            {
                "RegisterType": "3",
                "Address": "40001",
                "Type": "U16",
                "Name": "STATUS",
                "Tag": "STATUS",
                "Factor": "1",
                "Offset": "0",
                "Unit": "",
                "Action": "4",
            },
            {
                "RegisterType": "3",
                "Address": "40002",
                "Type": "F32",
                "Name": "P_AC",
                "Tag": "P_AC",
                "Factor": "1",
                "Offset": "0",
                "Unit": "W",
                "Action": "4",
            },
            {
                "RegisterType": "3",
                "Address": "40004",
                "Type": "U64",
                "Name": "E_TOT",
                "Tag": "E_TOT",
                "Factor": "1",
                "Offset": "0",
                "Unit": "Wh",
                "Action": "4",
            },
        ]
        if not run_generator(
            GeneratorConfig(
                output=str(inv_csv),
                manufacturer="VirtualLab",
                model="Inverter",
                category="Inverter",
                strict_validation=True,
            ),
            inv_rows,
        ):
            raise RuntimeError("Failed to generate inverter CSV")

        inv_values = poll_sunpm_csv(inv_csv, server.host, server.port, unit_id=1)
        _assert_close(inv_values["STATUS"], 2.0, "Inverter.STATUS")
        _assert_close(inv_values["P_AC"], 12345.5, "Inverter.P_AC")
        _assert_close(inv_values["E_TOT"], 4295098371.0, "Inverter.E_TOT")

        inv_ini = tmp / "inverter.ini"
        ok, issues = convert_sunpm_csv_to_webdynsun_ini(inv_csv, inv_ini, split_64bit=True)
        if not ok:
            raise RuntimeError(f"Failed to convert inverter INI: {issues}")
        ini_values = poll_webdynsun_ini(inv_ini, server.host, server.port, unit_id=1)
        _assert_close(ini_values["STATUS"], 2.0, "INI.STATUS")
        _assert_close(ini_values["P_AC"], 12345.5, "INI.P_AC")
        _assert_close(ini_values["E_TOT"], 4295098371.0, "INI.E_TOT")

        meter_csv = tmp / "meter.csv"
        meter_rows = [
            {
                "RegisterType": "3",
                "Address": "101",
                "Type": "I16",
                "Name": "V_SF",
                "Tag": "V_SF",
                "Factor": "1",
                "Offset": "0",
                "Unit": "",
                "Action": "4",
            },
            {
                "RegisterType": "3",
                "Address": "102",
                "Type": "F32",
                "Name": "Voltage_F32",
                "Tag": "Voltage_F32",
                "Factor": "1",
                "Offset": "0",
                "Unit": "V",
                "Action": "4",
            },
            {
                "RegisterType": "3",
                "Address": "104",
                "Type": "U16",
                "Name": "Voltage_Scaled",
                "Tag": "Voltage_Scaled",
                "Factor": "0.01",
                "Offset": "0",
                "Unit": "V",
                "Action": "4",
            },
        ]
        if not run_generator(
            GeneratorConfig(
                output=str(meter_csv),
                manufacturer="VirtualLab",
                model="Meter",
                category="Meter",
                address_offset=-1,
                strict_validation=True,
            ),
            meter_rows,
        ):
            raise RuntimeError("Failed to generate meter CSV")

        meter_values = poll_sunpm_csv(meter_csv, server.host, server.port, unit_id=2)
        _assert_close(meter_values["V_SF"], -2.0, "Meter.V_SF")
        _assert_close(meter_values["Voltage_F32"], 230.25, "Meter.Voltage_F32")
        _assert_close(meter_values["Voltage_Scaled"], 230.25, "Meter.Voltage_Scaled")

        bess_csv = tmp / "bess.csv"
        bess_rows = [
            {
                "RegisterType": "4",
                "Address": str(1000 + idx),
                "Type": "U16",
                "Name": f"Cell_V_{idx + 1:03d}",
                "Tag": f"CELL_V_{idx + 1:03d}",
                "Factor": "0.001",
                "Offset": "0",
                "Unit": "V",
                "Action": "4",
            }
            for idx in range(260)
        ] + [
            {
                "RegisterType": "4",
                "Address": str(2000 + idx),
                "Type": "U16",
                "Name": f"Cell_T_{idx + 1:02d}",
                "Tag": f"CELL_T_{idx + 1:02d}",
                "Factor": "1",
                "Offset": "-40",
                "Unit": "degC",
                "Action": "4",
            }
            for idx in range(80)
        ]
        if not run_generator(
            GeneratorConfig(
                output=str(bess_csv),
                manufacturer="VirtualLab",
                model="FlagshipBESS",
                category="Battery",
                strict_validation=True,
            ),
            bess_rows,
        ):
            raise RuntimeError("Failed to generate BESS CSV")

        bess_values = poll_sunpm_csv(bess_csv, server.host, server.port, unit_id=3)
        if len(bess_values) != 340:
            raise AssertionError(f"Expected 340 BESS signals, got {len(bess_values)}")
        for idx in range(260):
            expected_v = (3200 + (idx % 15) * 10) * 0.001
            _assert_close(bess_values[f"Cell_V_{idx + 1:03d}"], expected_v, f"Cell_V_{idx + 1}")
        for idx in range(80):
            expected_t = float(60 + (idx % 25) - 40)
            _assert_close(bess_values[f"Cell_T_{idx + 1:02d}"], expected_t, f"Cell_T_{idx + 1}")

    return {"status": "PASS", "units": 3, "signals_verified": 346}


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
