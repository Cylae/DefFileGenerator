"""Shared bounds and type maps for the live Modbus prober."""

from __future__ import annotations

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
