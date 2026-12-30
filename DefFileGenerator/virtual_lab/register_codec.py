"""WebdynSunPM register encode/decode helpers for the virtual Modbus lab."""

from __future__ import annotations

import ipaddress
import re
import struct
from collections.abc import Sequence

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
