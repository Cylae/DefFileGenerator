"""Protocol intelligence helpers: Modicon addresses, byte order, scaling and units."""

from __future__ import annotations

import math
import re
from typing import Any

VALID_ADDRESS_CONVENTIONS = ("auto", "modicon5", "modicon6", "none")
VALID_BYTE_ORDERS = ("ABCD", "CDAB", "BADC", "DCBA")
VALID_DEDUPLICATE_POLICIES = ("warn", "drop", "strict")

_BYTE_ORDER_SUFFIX = {"ABCD": "", "CDAB": "_W", "BADC": "_B", "DCBA": "_WB"}

_MODICON_FC = {0: "Coil", 1: "Discrete", 3: "Input", 4: "Holding"}
_FC_TO_PREFIX = {"coil": 0, "discrete": 1, "input": 3, "holding": 4}


def resolve_modicon_address(raw_address: int, convention: str = "auto") -> tuple[int, str | None]:
    """Convert a Modicon-style address (e.g. 40001) to (zero-based address, register type)."""
    if convention not in VALID_ADDRESS_CONVENTIONS:
        raise ValueError(f"Unknown address convention: {convention!r}")
    if convention == "none":
        return raw_address, None
    digits = 5 if convention == "modicon5" else 6 if convention == "modicon6" else 0
    if convention == "auto":
        if 100001 <= raw_address <= 465536:
            digits = 6
        elif 10001 <= raw_address <= 49999:
            digits = 5
        else:
            return raw_address, None
    base = 10 ** (digits - 1)
    prefix = raw_address // base
    offset = raw_address % base
    reg_type = _MODICON_FC.get(prefix)
    if reg_type is None or offset < 1:
        return raw_address, None
    return offset - 1, reg_type


def apply_byte_order(dtype: str, byte_order: str | None) -> str:
    """Append the type suffix matching an explicit byte order (ABCD/CDAB/BADC/DCBA)."""
    if not byte_order:
        return dtype
    order = byte_order.strip().upper()
    if order not in VALID_BYTE_ORDERS:
        raise ValueError(f"Unknown byte order: {byte_order!r}")
    base = re.sub(r"_(WB|W|B)$", "", dtype)
    return base + _BYTE_ORDER_SUFFIX[order]


_SCALE_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"^\s*[x*]\s*(-?\d+(?:\.\d+)?)\s*[A-Za-z%]*\s*$", re.I), "mul"),
    (re.compile(r"^\s*/\s*(-?\d+(?:\.\d+)?)\s*[A-Za-z%]*\s*$"), "div"),
    (re.compile(r"^\s*10\s*\^\s*(-?\d+)\s*$"), "pow"),
    (
        re.compile(r"^\s*(?:raw|x)\s*\*\s*(-?\d+(?:\.\d+)?)\s*([+-])\s*(\d+(?:\.\d+)?)\s*$", re.I),
        "lin",
    ),
    (re.compile(r"^\s*(\d+(?:\.\d+)?)\s*[A-Za-z%]+\s*$"), "unit"),
)


def parse_scaling_expression(text: str) -> tuple[float, float] | None:
    """Parse a scaling expression into (gain, offset); None when unrecognised."""
    for pattern, kind in _SCALE_PATTERNS:
        m = pattern.match(text)
        if not m:
            continue
        gain: float
        offset = 0.0
        if kind in ("mul", "unit"):
            gain = float(m.group(1))
        elif kind == "div":
            divisor = float(m.group(1))
            if divisor == 0:
                return None
            gain = 1.0 / divisor
        elif kind == "pow":
            gain = 10.0 ** int(m.group(1))
        else:
            gain = float(m.group(1))
            offset = float(m.group(3)) * (1 if m.group(2) == "+" else -1)
        if not math.isfinite(gain) or gain == 0:
            return None
        return gain, offset
    return None


_EMBEDDED_UNIT_RE = re.compile(r"^(.*?)\s*[\[(]\s*([^\])]{1,8})\s*[\])]\s*$")

_UNIT_CANON = {
    "volt": "V",
    "volts": "V",
    "v": "V",
    "amp": "A",
    "amps": "A",
    "ampere": "A",
    "a": "A",
    "watt": "W",
    "watts": "W",
    "w": "W",
    "kw": "kW",
    "kwh": "kWh",
    "hz": "Hz",
    "hertz": "Hz",
    "var": "var",
    "kvar": "kvar",
    "va": "VA",
    "kva": "kVA",
    "degc": "\u00b0C",
    "celsius": "\u00b0C",
    "percent": "%",
    "pct": "%",
}


def extract_embedded_unit(name: str) -> tuple[str, str]:
    """Split 'Voltage (V)' into ('Voltage', 'V'); unit empty when absent."""
    m = _EMBEDDED_UNIT_RE.match(name)
    if not m or not m.group(1).strip():
        return name, ""
    return m.group(1).strip(), m.group(2).strip()


def canonicalize_unit(unit: str) -> str:
    """Return the canonical spelling of a unit, or the input unchanged."""
    return _UNIT_CANON.get(unit.strip().lower(), unit)


def register_sort_key(row: dict[str, Any]) -> tuple[int, int, str]:
    """Deterministic sort key: (type order, address, name)."""
    order = {"coil": 0, "discrete": 1, "input": 2, "holding": 3}
    rtype = str(row.get("register_type") or row.get("Type") or "").lower()
    try:
        addr = int(row.get("address", row.get("Address", 0)))
    except (TypeError, ValueError):
        addr = 0
    return order.get(rtype, 9), addr, str(row.get("name", row.get("Name", "")))
