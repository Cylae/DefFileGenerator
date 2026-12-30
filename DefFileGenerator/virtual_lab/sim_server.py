"""Loopback Modbus TCP server and in-memory equipment units."""

from __future__ import annotations

import socket
import socketserver
import struct
import threading
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field

from DefFileGenerator.virtual_lab.fault_injection import (
    EXCEPTION_CODES,
    FaultInjector,
    FaultMode,
)
from DefFileGenerator.virtual_lab.register_codec import (
    _MAX_READ_BITS,
    _MAX_READ_REGS,
    _SOCKET_TIMEOUT_S,
    encode_f32,
    encode_i16,
    encode_u16,
    encode_u64,
)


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
