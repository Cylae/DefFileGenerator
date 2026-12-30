"""Loopback Modbus TCP client helpers."""

from __future__ import annotations

import socket
import struct

from DefFileGenerator.virtual_lab.register_codec import _MAX_READ_BITS, _MAX_READ_REGS
from DefFileGenerator.virtual_lab.sim_server import _recv_exact, _unpack_bits_lsb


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
