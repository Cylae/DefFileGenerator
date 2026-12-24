"""Loopback Modbus TCP equipment simulator and closed-loop CSV/INI pollers."""

from __future__ import annotations

import argparse
import csv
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
from typing import Any

_MAX_READ_REGS = 125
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
    "U64": 4,
    "I64": 4,
    "S64": 4,
    "F64": 4,
}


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


def _apply_swap_for_encoding(words: Sequence[int], swap_suffix: str) -> list[int]:
    """Apply inverse word/byte swaps so decode_registers(..., dtype_suffix) recovers raw value."""
    out = [int(w) & 0xFFFF for w in words]
    if "B" in swap_suffix:
        out = [((w & 0xFF) << 8) | ((w >> 8) & 0xFF) for w in out]
    if "W" in swap_suffix and len(out) >= 2:
        out = list(reversed(out))
    return out


def _reorder_words(words: Sequence[int], swap_suffix: str) -> bytes:
    ordered = list(words)
    if "W" in swap_suffix and len(ordered) >= 2:
        if len(ordered) == 2:
            ordered = [ordered[1], ordered[0]]
        elif len(ordered) == 4:
            ordered = [ordered[3], ordered[2], ordered[1], ordered[0]]
    raw = b"".join(struct.pack(">H", int(w) & 0xFFFF) for w in ordered)
    if "B" in swap_suffix:
        swapped = bytearray()
        for idx in range(0, len(raw), 2):
            swapped.extend((raw[idx + 1], raw[idx]))
        return bytes(swapped)
    return raw


def _parse_sunpm_address(raw_addr: str, dtype: str = "") -> tuple[int, int | None, int | None]:
    clean = raw_addr.strip()
    bit_match = re.fullmatch(r"(\d+)_(\d+)_(\d+)", clean)
    if bit_match:
        return int(bit_match.group(1)), int(bit_match.group(2)), int(bit_match.group(3))
    len_match = re.fullmatch(r"(\d+)_(\d+)", clean)
    if len_match:
        base = dtype.strip().upper().split("_", 1)[0]
        if base in {"U8", "I8"}:
            return int(len_match.group(1)), int(len_match.group(2)), None
        return int(len_match.group(1)), None, None
    return int(clean), None, None


def _word_count_for_type(dtype: str, bit_width: int | None) -> int:
    base = dtype.split("_", 1)[0].upper()
    if base == "BITS":
        return 1 if bit_width is None or bit_width <= 16 else 2
    if base in _TYPE_WORDS:
        return _TYPE_WORDS[base]
    raise ValueError(f"Unsupported simulated register type: {dtype}")


def decode_registers(
    words: Sequence[int],
    dtype: str,
    *,
    bit_offset: int | None = None,
    bit_width: int | None = None,
) -> float:
    """Decode big-endian or swapped Modbus words matching a WebdynSunPM type."""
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


@dataclass
class EquipmentUnit:
    """In-memory register banks (FC -> {address: uint16}) for one Modbus unit ID."""

    unit_id: int
    name: str
    banks: dict[int, dict[int, int]] = field(default_factory=dict)

    def set_words(self, fc: int, start_addr: int, words: Sequence[int]) -> None:
        bank = self.banks.setdefault(fc, {})
        for offset, word in enumerate(words):
            bank[start_addr + offset] = int(word) & 0xFFFF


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


class _ModbusTCPServer(socketserver.ThreadingMixIn, socketserver.TCPServer):
    allow_reuse_address = True
    daemon_threads = True

    def __init__(
        self,
        server_address: tuple[str, int],
        units: Mapping[int, EquipmentUnit],
    ) -> None:
        self.units = dict(units)
        super().__init__(server_address, _ModbusHandler)


class _ModbusHandler(socketserver.BaseRequestHandler):
    def handle(self) -> None:
        conn = self.request
        conn.settimeout(_SOCKET_TIMEOUT_S)
        server = self.server
        if not isinstance(server, _ModbusTCPServer):
            return
        while True:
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
            if fc not in {3, 4} or len(pdu) != 5:
                err = struct.pack(">HHHBBB", trans_id, 0, 3, unit_id, fc | 0x80, 0x01)
                conn.sendall(err)
                continue
            start_addr, count = struct.unpack(">HH", pdu[1:5])
            if count < 1 or count > _MAX_READ_REGS:
                err = struct.pack(">HHHBBB", trans_id, 0, 3, unit_id, fc | 0x80, 0x03)
                conn.sendall(err)
                continue
            unit = server.units.get(unit_id)
            bank = unit.banks.get(fc, {}) if unit is not None else {}
            if not all((start_addr + offset) in bank for offset in range(count)):
                err = struct.pack(">HHHBBB", trans_id, 0, 3, unit_id, fc | 0x80, 0x02)
                conn.sendall(err)
                continue
            payload = b"".join(struct.pack(">H", bank[start_addr + i]) for i in range(count))
            reply = (
                struct.pack(">HHHBBB", trans_id, 0, 3 + len(payload), unit_id, fc, len(payload))
                + payload
            )
            conn.sendall(reply)


class VirtualModbusServer:
    """Context-managed loopback Modbus TCP server bound exclusively to 127.0.0.1."""

    def __init__(self, units: Mapping[int, EquipmentUnit] | None = None, port: int = 0) -> None:
        self._units = dict(units) if units is not None else build_default_lab_units()
        self._server = _ModbusTCPServer(("127.0.0.1", port), self._units)
        self._thread = threading.Thread(target=self._server.serve_forever, daemon=True)

    @property
    def host(self) -> str:
        return "127.0.0.1"

    @property
    def port(self) -> int:
        return int(self._server.server_address[1])

    def start(self) -> VirtualModbusServer:
        self._thread.start()
        return self

    def stop(self) -> None:
        self._server.shutdown()
        self._server.server_close()
        self._thread.join(timeout=2.0)

    def __enter__(self) -> VirtualModbusServer:
        return self.start()

    def __exit__(self, *_exc: object) -> None:
        self.stop()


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
    result: list[int] = []
    with socket.create_connection((host, port), timeout=timeout) as sock:
        sock.settimeout(timeout)
        remaining = count
        cursor = start_addr
        trans_id = 1
        while remaining > 0:
            chunk = min(remaining, _MAX_READ_REGS)
            wire_tid = trans_id & 0xFFFF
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
            result.extend(
                struct.unpack(">H", payload[i : i + 2])[0] for i in range(0, byte_count, 2)
            )
            cursor += chunk
            remaining -= chunk
            trans_id += 1
    return result


def poll_sunpm_csv(
    csv_path: Path,
    host: str,
    port: int,
    unit_id: int = 1,
    timeout: float = 2.0,
    *,
    skip_non_numeric: bool = False,
    max_registers: int | None = None,
) -> dict[str, float]:
    """Poll live Modbus TCP registers described by a generated WebdynSunPM CSV."""
    text = csv_path.read_text(encoding="utf-8-sig")
    rows = [r for r in csv.reader(text.splitlines(), delimiter=";") if r and any(r)]
    if not rows or rows[0][0] != "Modbus":
        raise ValueError(f"Invalid WebdynSunPM header in {csv_path}")
    values: dict[str, float] = {}
    data_rows = rows[1 : 1 + max_registers] if max_registers is not None else rows[1:]
    for row_num, cols in enumerate(data_rows, start=2):
        if len(cols) != 11:
            raise ValueError(f"Row {row_num}: expected 11 columns, got {len(cols)}")
        fc = int(cols[1])
        dtype = cols[3].strip().upper()
        base_dtype = dtype.split("_", 1)[0]
        label = cols[5].strip()
        coeff = float(cols[7] or "1")
        offset = float(cols[8] or "0")
        action = int(cols[10] or "0")
        if action == 0:
            continue
        if skip_non_numeric and (
            fc not in {3, 4}
            or base_dtype in {"STRING", "RAW", "IP", "IPV6", "MAC"}
            or base_dtype.startswith("STR")
        ):
            continue
        start_addr, bit_offset, bit_width = _parse_sunpm_address(cols[2], dtype)
        word_count = _word_count_for_type(dtype, bit_width)
        words = read_registers(host, port, unit_id, fc, start_addr, word_count, timeout=timeout)
        raw_val = decode_registers(words, dtype, bit_offset=bit_offset, bit_width=bit_width)
        values[label] = raw_val * coeff + offset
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
    """Poll live Modbus TCP registers described by a generated WebdynSun Classic .ini."""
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

    req_buffers: dict[int, list[int]] = {}
    for req_id, (fc, start_addr, reg_count) in requests_by_id.items():
        if skip_non_numeric and fc not in {3, 4}:
            continue
        req_buffers[req_id] = read_registers(
            host, port, unit_id, fc, start_addr, reg_count, timeout=timeout
        )

    values: dict[str, float] = {}
    for cols in raw_vars:
        req_id = int(cols[1])
        if skip_non_numeric and req_id not in req_buffers:
            continue
        name = cols[2]
        var_type = int(cols[3])
        var_signed = int(cols[4])
        pos = int(cols[5]) - 1
        coeff_a = float(cols[8] or "1")
        coeff_b = float(cols[9] or "0")
        action = int(cols[11] or "0")
        if action == 0:
            continue
        if skip_non_numeric and var_type not in {1, 2, 3, 4, 5, 6, 7, 8}:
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
    base_dtype: str, idx: int, bit_offset: int | None, bit_width: int | None
) -> tuple[float, list[int]]:
    if base_dtype == "U16":
        val = float(1000 + idx)
        return val, encode_u16(int(val))
    if base_dtype == "I16":
        val = float(-(100 + idx))
        return val, encode_i16(int(val))
    if base_dtype == "U32":
        val = float(70000 + idx * 13)
        return val, encode_u32(int(val))
    if base_dtype in {"I32", "S32"}:
        val = float(-(70000 + idx * 13))
        return val, encode_i32(int(val))
    if base_dtype == "F32":
        val = float(round(123.5 + idx * 0.25, 2))
        return val, encode_f32(val)
    if base_dtype == "U64":
        val = float((1 << 33) + idx * 17)
        return val, encode_u64(int(val))
    if base_dtype in {"I64", "S64"}:
        val = float(-((1 << 33) + idx * 17))
        return val, encode_i64(int(val))
    if base_dtype == "F64":
        val = float(123456.75 + idx * 0.125)
        return val, encode_f64(val)
    if base_dtype == "BITS":
        b_off = bit_offset or 0
        b_wid = bit_width or 16
        mask = (1 << min(b_wid, 8)) - 1
        raw_slice = (idx % mask) + 1 if mask > 1 else 1
        raw_slice &= (1 << b_wid) - 1
        return float(raw_slice), encode_u16((raw_slice << b_off) & 0xFFFF)
    if base_dtype == "U8":
        raw_b = 42 + (idx % 100)
        word = (raw_b << 8) if bit_offset == 0 else raw_b
        return float(raw_b), encode_u16(word)
    if base_dtype == "I8":
        raw_s = -(20 + (idx % 50))
        u_b = raw_s & 0xFF
        word = (u_b << 8) if bit_offset == 0 else u_b
        return float(raw_s), encode_u16(word)
    raise ValueError(f"Unsupported type for loopback verification: {base_dtype}")


def verify_definition_loopback(
    csv_path: Path,
    ini_path: Path | None = None,
    *,
    max_registers: int = 250,
) -> dict[str, Any]:
    """Spin up a loopback VirtualModbusServer and verify CSV (and optional INI) round-trip values."""
    text = csv_path.read_text(encoding="utf-8-sig")
    rows = list(csv.reader(text.splitlines(), delimiter=";"))
    if not rows or len(rows[0]) != 11:
        raise ValueError(f"Invalid WebdynSunPM header in {csv_path}")

    unit = EquipmentUnit(unit_id=1, name="LoopbackDUT")
    occupied: set[tuple[int, int]] = set()
    expected_csv: dict[str, float] = {}
    bit_slice_labels: set[str] = set()
    skipped_non_numeric = 0

    for idx, cols in enumerate(rows[1 : 1 + max_registers], start=1):
        if len(cols) != 11:
            continue
        fc = int(cols[1])
        dtype = cols[3].strip().upper()
        base_dtype, _, swap_suffix = dtype.partition("_")
        label = cols[5].strip()
        coeff = float(cols[7] or "1")
        offset = float(cols[8] or "0")
        action = int(cols[10] or "0")
        if action == 0:
            continue
        if (
            fc not in {3, 4}
            or base_dtype in {"STRING", "RAW", "IP", "IPV6", "MAC"}
            or base_dtype.startswith("STR")
        ):
            skipped_non_numeric += 1
            continue

        start_addr, bit_offset, bit_width = _parse_sunpm_address(cols[2], dtype)
        word_count = _word_count_for_type(dtype, bit_width)
        slots = [(fc, start_addr + w) for w in range(word_count)]
        if any(slot in occupied for slot in slots):
            continue
        occupied.update(slots)

        raw_val, be_words = _encode_synthetic_raw(base_dtype, idx, bit_offset, bit_width)
        wire_words = _apply_swap_for_encoding(be_words, swap_suffix)
        unit.set_words(fc, start_addr, wire_words)
        expected_csv[label] = raw_val * coeff + offset
        if base_dtype == "BITS" and not (bit_offset == 0 and bit_width == 16):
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
                    if r_fc in {3, 4}:
                        bank = unit.banks.setdefault(r_fc, {})
                        for addr in range(r_start, r_start + r_nb):
                            bank.setdefault(addr, 0)

    mismatches: list[str] = []
    ini_signals_verified = 0
    with VirtualModbusServer({1: unit}) as server:
        polled_csv = poll_sunpm_csv(
            csv_path,
            server.host,
            server.port,
            unit_id=1,
            skip_non_numeric=True,
            max_registers=max_registers,
        )
        for label, expected in expected_csv.items():
            if label not in polled_csv:
                mismatches.append(f"CSV missing signal {label!r}")
                continue
            actual = polled_csv[label]
            tol = max(1e-3, abs(expected) * 1e-4)
            if not math.isfinite(actual) or abs(actual - expected) > tol:
                mismatches.append(f"CSV {label}: expected {expected}, got {actual}")

        if ini_path is not None and ini_path.is_file():
            polled_ini = poll_webdynsun_ini(
                ini_path, server.host, server.port, unit_id=1, skip_non_numeric=True
            )
            if expected_csv and not polled_ini:
                mismatches.append("INI polling returned 0 signals")
            for label, expected in expected_csv.items():
                if label in polled_ini and label not in bit_slice_labels:
                    ini_signals_verified += 1
                    actual = polled_ini[label]
                    tol = max(1e-3, abs(expected) * 1e-4)
                    if not math.isfinite(actual) or abs(actual - expected) > tol:
                        mismatches.append(f"INI {label}: expected {expected}, got {actual}")

    return {
        "passed": len(mismatches) == 0,
        "csv_signals_verified": len(expected_csv),
        "ini_signals_verified": ini_signals_verified,
        "skipped_non_numeric": skipped_non_numeric,
        "mismatches": mismatches[:25],
    }


def _assert_close(actual: float, expected: float, label: str, tol: float = 1e-3) -> None:
    if not math.isfinite(actual) or abs(actual - expected) > tol:
        raise AssertionError(f"{label}: expected {expected}, got {actual}")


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
