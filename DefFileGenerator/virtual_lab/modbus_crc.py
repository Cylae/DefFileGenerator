"""Modbus RTU CRC-16 helpers."""

from __future__ import annotations

import struct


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
