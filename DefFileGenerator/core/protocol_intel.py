"""Protocol intelligence helpers: Modicon addresses, byte order, scaling, units, and sorting."""

from __future__ import annotations

import math
import re
from typing import Any

from .types_and_addresses import normalize_address_val

VALID_ADDRESS_CONVENTIONS: tuple[str, ...] = ("none", "auto", "modicon5", "modicon6", "one_based")
VALID_BYTE_ORDERS: tuple[str, ...] = ("ABCD", "CDAB", "BADC", "DCBA")
VALID_DEDUPLICATE_POLICIES: tuple[str, ...] = ("warn", "drop", "strict")

_BYTE_ORDER_SUFFIX: dict[str, str] = {
    "ABCD": "",
    "CDAB": "_W",
    "BADC": "_B",
    "DCBA": "_WB",
}
_MULTI_WORD_TYPES: frozenset[str] = frozenset({"U32", "I32", "F32", "U64", "I64", "F64", "STRING"})
_SINGLE_WORD_TYPES: frozenset[str] = frozenset({"U16", "I16"})
_MODICON_FC: dict[int, str] = {0: "Coil", 1: "Discrete", 3: "Input", 4: "Holding"}
_SUFFIX_RE = re.compile(r"_(WB|W|B)$", re.IGNORECASE)


def resolve_modicon_address(raw_address: int, convention: str = "auto") -> tuple[int, str | None]:
    """Convert a Modicon-style or 1-based address to (0-based address, inferred register type)."""
    if convention not in VALID_ADDRESS_CONVENTIONS:
        raise ValueError(f"Unknown address convention: {convention!r}")
    if convention == "none":
        return raw_address, None
    if convention == "one_based":
        return (raw_address - 1, None) if raw_address >= 1 else (raw_address, None)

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
    max_offset = 9999 if digits == 5 else 65536
    if reg_type is None or not (1 <= offset <= max_offset):
        return raw_address, None
    return offset - 1, reg_type


def resolve_modicon_address_str(address: str, convention: str = "none") -> tuple[str, str | None]:
    """Resolve Modicon or 1-based base address in a Webdyn address string (preserving suffixes)."""
    if convention not in VALID_ADDRESS_CONVENTIONS:
        raise ValueError(f"Unknown address convention: {convention!r}")
    clean = address.strip()
    if convention == "none" or not clean:
        return address, None

    base_str, sep, suffix = clean.partition("_")
    if base_str.isascii() and base_str.isdigit():
        raw_int = int(base_str, 10)
    else:
        norm_base = normalize_address_val(base_str)
        if not norm_base or not re.fullmatch(r"-?\d+", norm_base):
            return address, None
        raw_int = int(norm_base)

    resolved_int, reg_type = resolve_modicon_address(raw_int, convention)
    resolved_str = f"{resolved_int}{sep}{suffix}" if sep else str(resolved_int)
    return resolved_str, reg_type


def apply_byte_order(dtype: str, byte_order: str | None, *, override: bool = True) -> str:
    """Apply an explicit Modbus byte-order (ABCD/CDAB/BADC/DCBA) to a normalized type."""
    if not byte_order:
        return dtype
    order = byte_order.strip().upper()
    if order not in VALID_BYTE_ORDERS:
        raise ValueError(f"Unknown byte order: {byte_order!r}")

    if not override and _SUFFIX_RE.search(dtype):
        return dtype

    base = _SUFFIX_RE.sub("", dtype).upper()
    if base in _MULTI_WORD_TYPES:
        return f"{base}{_BYTE_ORDER_SUFFIX[order]}"
    if base in _SINGLE_WORD_TYPES:
        return f"{base}_B" if order in {"BADC", "DCBA"} else base
    return dtype


_NUM_RE = r"[+-]?(?:\d+(?:\.\d+)?|\.\d+)"
_UNIT_TAIL_RE = r"(?:\s+[A-Za-z%\u00b0\u2103\u2109\u03a9\u00b2][A-Za-z0-9/%^\u00b0\u00b2.-]*|\s*%)?"

_MUL_RE = re.compile(rf"^\s*[x*\u00d7]\s*({_NUM_RE}){_UNIT_TAIL_RE}\s*$", re.IGNORECASE)
_DIV_RE = re.compile(rf"^\s*(?:1\s*[:/]\s*|[/\u00f7]\s*)({_NUM_RE}){_UNIT_TAIL_RE}\s*$")
_POW_RE = re.compile(r"^\s*10\s*(?:\^|\*\*)\s*([+-]?\d+)\s*$")
_LIN_MUL_RE = re.compile(
    rf"^\s*(?:raw|x)\s*\*\s*({_NUM_RE})(?:\s*([+-])\s*({_NUM_RE}))?\s*$",
    re.IGNORECASE,
)
_REV_MUL_RE = re.compile(
    rf"^\s*({_NUM_RE})\s*\*\s*(?:raw|x)(?:\s*([+-])\s*({_NUM_RE}))?\s*$",
    re.IGNORECASE,
)
_LIN_DIV_RE = re.compile(
    rf"^\s*(?:raw|x)\s*[/\u00f7]\s*({_NUM_RE})(?:\s*([+-])\s*({_NUM_RE}))?\s*$",
    re.IGNORECASE,
)
_PAREN_LIN_DIV_RE = re.compile(
    rf"^\s*\(\s*(?:raw|x)\s*([+-])\s*({_NUM_RE})\s*\)\s*[/\u00f7]\s*({_NUM_RE})\s*$",
    re.IGNORECASE,
)
_PAREN_LIN_MUL_RE = re.compile(
    rf"^\s*\(\s*(?:raw|x)\s*([+-])\s*({_NUM_RE})\s*\)\s*\*\s*({_NUM_RE})\s*$",
    re.IGNORECASE,
)
_RES_UNIT_RE = re.compile(
    rf"^\s*({_NUM_RE})(?:\s+[A-Za-z%\u00b0\u2103\u2109\u03a9][A-Za-z0-9/%^\u00b0\u00b2.-]*|\s*%)\s*$"
)


def parse_scaling_expression(text: str) -> tuple[float, float] | None:
    """Parse datasheet scaling expressions into (gain, offset); None when unrecognized/invalid."""
    if not text or not isinstance(text, str):
        return None

    gain: float
    offset = 0.0

    if m := _MUL_RE.match(text):
        gain = float(m.group(1))
    elif m := _DIV_RE.match(text):
        divisor = float(m.group(1))
        if divisor == 0 or not math.isfinite(divisor):
            return None
        gain = 1.0 / divisor
    elif m := _POW_RE.match(text):
        exp = int(m.group(1))
        if abs(exp) > 100:
            return None
        gain = 10.0**exp
    elif m := _LIN_MUL_RE.match(text):
        gain = float(m.group(1))
        if m.group(2) and m.group(3):
            offset = float(m.group(3)) * (1.0 if m.group(2) == "+" else -1.0)
    elif m := _REV_MUL_RE.match(text):
        gain = float(m.group(1))
        if m.group(2) and m.group(3):
            offset = float(m.group(3)) * (1.0 if m.group(2) == "+" else -1.0)
    elif m := _LIN_DIV_RE.match(text):
        divisor = float(m.group(1))
        if divisor == 0 or not math.isfinite(divisor):
            return None
        gain = 1.0 / divisor
        if m.group(2) and m.group(3):
            offset = float(m.group(3)) * (1.0 if m.group(2) == "+" else -1.0)
    elif m := _PAREN_LIN_DIV_RE.match(text):
        divisor = float(m.group(3))
        if divisor == 0 or not math.isfinite(divisor):
            return None
        shift = float(m.group(2)) * (1.0 if m.group(1) == "+" else -1.0)
        gain = 1.0 / divisor
        offset = shift / divisor
    elif m := _PAREN_LIN_MUL_RE.match(text):
        gain = float(m.group(3))
        shift = float(m.group(2)) * (1.0 if m.group(1) == "+" else -1.0)
        offset = shift * gain
    elif m := _RES_UNIT_RE.match(text):
        gain = float(m.group(1))
    else:
        return None

    if not math.isfinite(gain) or not math.isfinite(offset) or gain == 0:
        return None
    return gain, offset


_CASE_SENSITIVE_UNITS: dict[str, str] = {
    "mW": "mW",
    "MW": "MW",
    "mWh": "mWh",
    "MWh": "MWh",
    "mV": "mV",
    "MV": "MV",
    "mA": "mA",
    "MA": "MA",
    "mVA": "mVA",
    "MVA": "MVA",
    "mHz": "mHz",
    "MHz": "MHz",
    "mvar": "mvar",
    "Mvar": "Mvar",
    "mvarh": "mvarh",
    "Mvarh": "Mvarh",
    "mOhm": "m\u03a9",
    "mohm": "m\u03a9",
    "MOhm": "M\u03a9",
}

_UNIT_CANON: dict[str, str] = {
    "volt": "V",
    "volts": "V",
    "v": "V",
    "kv": "kV",
    "amp": "A",
    "amps": "A",
    "ampere": "A",
    "amperes": "A",
    "a": "A",
    "ka": "kA",
    "watt": "W",
    "watts": "W",
    "w": "W",
    "kw": "kW",
    "wh": "Wh",
    "kwh": "kWh",
    "mwh": "MWh",
    "va": "VA",
    "kva": "kVA",
    "mva": "MVA",
    "var": "var",
    "kvar": "kvar",
    "varh": "varh",
    "kvarh": "kvarh",
    "hz": "Hz",
    "hertz": "Hz",
    "degc": "\u00b0C",
    "deg c": "\u00b0C",
    "celsius": "\u00b0C",
    "\u00b0c": "\u00b0C",
    "\u2103": "\u00b0C",
    "degf": "\u00b0F",
    "deg f": "\u00b0F",
    "fahrenheit": "\u00b0F",
    "\u00b0f": "\u00b0F",
    "\u2109": "\u00b0F",
    "percent": "%",
    "pct": "%",
    "%": "%",
    "%rh": "%RH",
    "% rh": "%RH",
    "ohm": "\u03a9",
    "ohms": "\u03a9",
    "\u03c9": "\u03a9",
    "\u03a9": "\u03a9",
    "kohm": "k\u03a9",
    "k\u03c9": "k\u03a9",
    "k\u03a9": "k\u03a9",
    "w/m2": "W/m\u00b2",
    "w/m\u00b2": "W/m\u00b2",
    "m/s": "m/s",
    "km/h": "km/h",
    "hpa": "hPa",
    "pa": "Pa",
    "bar": "bar",
    "ppm": "ppm",
    "rpm": "rpm",
    "ah": "Ah",
    "db": "dB",
    "sec": "s",
    "secs": "s",
    "second": "s",
    "seconds": "s",
    "ms": "ms",
    "msec": "ms",
    "min": "min",
    "mins": "min",
    "hr": "h",
    "hrs": "h",
    "hour": "h",
    "hours": "h",
}

_SINGLE_LETTER_EXACT_UNITS: frozenset[str] = frozenset({"V", "A", "W", "K", "s", "h"})
_MULTI_CHAR_KNOWN_UNITS: frozenset[str] = frozenset(_UNIT_CANON.keys()) | frozenset(
    u.lower() for u in _CASE_SENSITIVE_UNITS
)
_CONTEXT_GUARD_WORDS: frozenset[str] = frozenset(
    {"string", "mppt", "phase", "input", "channel", "tracker", "bank", "bus"}
)
_EMBEDDED_UNIT_RE = re.compile(r"^(.*?)\s*[\[(]\s*([^\])]{1,12})\s*[\])]\s*$")


def canonicalize_unit(unit: str) -> str:
    """Return the canonical spelling of an engineering unit, or the trimmed input unchanged."""
    clean = unit.strip()
    if not clean:
        return ""
    if clean in _CASE_SENSITIVE_UNITS:
        return _CASE_SENSITIVE_UNITS[clean]
    return _UNIT_CANON.get(clean.lower(), clean)


def extract_embedded_unit(name: str) -> tuple[str, str]:
    """Split 'Voltage (V)' into ('Voltage', 'V') when the suffix is a recognized unit."""
    m = _EMBEDDED_UNIT_RE.match(name)
    if not m:
        return name, ""
    prefix = m.group(1).strip()
    raw_unit = m.group(2).strip()
    if not prefix or not raw_unit:
        return name, ""

    if len(raw_unit) == 1:
        if raw_unit not in _SINGLE_LETTER_EXACT_UNITS and raw_unit != "%":
            return name, ""
        if raw_unit == "A" and any(w in prefix.lower() for w in _CONTEXT_GUARD_WORDS):
            return name, ""
    elif raw_unit.lower() not in _MULTI_CHAR_KNOWN_UNITS:
        return name, ""

    return prefix, canonicalize_unit(raw_unit)


def register_sort_key(row: dict[str, Any]) -> tuple[int, int, int, str]:
    """Deterministic sort key: (FC order, base address, sub-offset, name)."""
    exact_fc = {
        "1": 1,
        "01": 1,
        "0x01": 1,
        "fc1": 1,
        "fc01": 1,
        "5": 1,
        "05": 1,
        "0x05": 1,
        "fc5": 1,
        "fc05": 1,
        "15": 1,
        "0x0f": 1,
        "0x15": 1,
        "fc15": 1,
        "2": 2,
        "02": 2,
        "0x02": 2,
        "fc2": 2,
        "fc02": 2,
        "3": 3,
        "03": 3,
        "0x03": 3,
        "fc3": 3,
        "fc03": 3,
        "6": 3,
        "06": 3,
        "0x06": 3,
        "fc6": 3,
        "fc06": 3,
        "16": 3,
        "10": 3,
        "0x10": 3,
        "fc16": 3,
        "fc10": 3,
        "4": 4,
        "04": 4,
        "0x04": 4,
        "fc4": 4,
        "fc04": 4,
    }
    raw_fc = next(
        (
            str(row[k]).strip().lower()
            for k in ("Info1", "register_type", "RegisterType", "Type")
            if row.get(k) not in (None, "")
        ),
        "",
    )
    if raw_fc in exact_fc:
        fc_order = exact_fc[raw_fc]
    elif "coil" in raw_fc:
        fc_order = 1
    elif "discrete" in raw_fc:
        fc_order = 2
    elif "holding" in raw_fc:
        fc_order = 3
    elif "input" in raw_fc:
        fc_order = 4
    else:
        fc_order = 9

    raw_addr_val = next(
        (row[k] for k in ("Info2", "address", "Address") if row.get(k) not in (None, "")),
        "0",
    )
    raw_addr = str(raw_addr_val).strip()
    base_str, _, sub_str = raw_addr.partition("_")
    norm_base = normalize_address_val(base_str)
    try:
        base_addr = int(norm_base)
    except (TypeError, ValueError):
        base_addr = 0

    sub_first = sub_str.partition("_")[0]
    sub_offset = int(sub_first) if (sub_first.isascii() and sub_first.isdigit()) else -1

    name = str(row.get("Name") or row.get("name") or "")
    return fc_order, base_addr, sub_offset, name
