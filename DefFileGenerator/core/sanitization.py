"""CSV formula injection defense, header normalization, and scaling math."""

from __future__ import annotations

import math
import re
from typing import Any

from .models import (
    _CSV_FORMULA_CHARS,
    _CSV_FULLWIDTH_TRIGGERS,
    _CSV_PREFIX_TRIGGERS,
    _CSV_STRIP_CHARS,
    _GROUPED_EU_RE,
    _GROUPED_US_RE,
    _UNICODE_LINE_BREAK_RE,
)


def sanitize_csv_field(val: Any) -> str:
    """Sanitize a CSV field value against DDE formula injection and multiline breaks."""
    if val is None:
        return ""
    if isinstance(val, (int, float)):
        if isinstance(val, float) and not math.isfinite(val):
            return ""
        return str(val)
    s = str(val)
    if not s:
        return ""

    if s.isascii() and s.isprintable() and s[0].isalnum():
        return s

    def _strip_controls(text: str) -> str:
        text = _UNICODE_LINE_BREAK_RE.sub(" ", text)
        return "".join(
            ch
            for ch in text
            if (ch == "\t" or (ord(ch) >= 32 and not (0x7F <= ord(ch) <= 0x9F)))
            and not (0xD800 <= ord(ch) <= 0xDFFF)
        )

    if s[0] in _CSV_PREFIX_TRIGGERS or s.startswith(_CSV_FULLWIDTH_TRIGGERS):
        return "'" + _strip_controls(s)

    s = _strip_controls(s)
    if not s:
        return ""

    stripped = s.lstrip(_CSV_STRIP_CHARS)
    if not stripped:
        return s

    if stripped[0] in _CSV_FORMULA_CHARS:
        if stripped in ("%", "%RH"):
            return s
        if "_" in stripped or "inf" in stripped.lower() or "nan" in stripped.lower():
            return "'" + s
        try:
            f = float(stripped)
            if math.isfinite(f):
                if s.startswith(" ") and not s.startswith("  ") and stripped.startswith("-"):
                    return "'" + s
                return s
        except ValueError:
            pass
        return "'" + s

    return s


def sanitize_unit(value: Any) -> str:
    """Preserve exact engineering symbols only in the unit column."""
    if isinstance(value, str) and value in ("% VRef", "%/min", "%/s"):
        return value
    return sanitize_csv_field(value)


def normalize_protocol(protocol_str: Any) -> str:
    """Normalize protocol string; ModbusRTU/ModbusTCP map to canonical 'Modbus'."""
    if protocol_str is None:
        return "Modbus"
    p = str(protocol_str).strip()
    if not p:
        return "Modbus"
    if p.lower() in (
        "modbus",
        "modbusrtu",
        "modbustcp",
        "modbus_rtu",
        "modbus_tcp",
        "modbus rtu",
        "modbus tcp",
        "rtu",
        "tcp",
    ):
        return "Modbus"
    return p


def valid_definition_header(header: list[str]) -> bool:
    """Check the SunPM header layout, accepting documented legacy Modbus aliases."""
    if 2 <= len(header) < 11 and header[0].lower() in {"modbusrtu", "modbustcp"}:
        return not any(header[5:])
    return (
        len(header) == 11
        and bool(header[0].strip())
        and normalize_protocol(header[0]) == "Modbus"
        and not any(header[5:])
    )


def parse_numeric(val: Any, default: float = 0.0) -> float:
    """Extract a finite float from fractions, European commas, or US thousands strings."""
    if val is None or str(val).strip() == "":
        return default
    s = str(val).strip()

    if not s.isascii() or "_" in s:
        return default
    if "," in s:
        if _GROUPED_US_RE.fullmatch(s):
            s = s.replace(",", "")
        elif _GROUPED_EU_RE.fullmatch(s):
            s = s.replace(".", "").replace(",", ".")
        elif "." not in s and "/" not in s:
            s = s.replace(",", ".")
        else:
            return default

    try:
        numerator, slash, denominator = s.partition("/")
        res = float(numerator)
        if slash:
            divisor = float(denominator)
            if divisor == 0 or not math.isfinite(divisor):
                return default
            res /= divisor
        if not math.isfinite(res) or (
            res == 0 and re.search(r"[1-9]", numerator.lower().partition("e")[0])
        ):
            return default
        return res
    except ValueError:
        return default


def calculate_coefficients(
    factor_str: Any, offset_str: Any, scale_factor_str: Any, *, reject_invalid: bool = False
) -> tuple[str, str]:
    """Calculate Webdyn linear scaling coefficients (CoefA, CoefB)."""
    has_factor = factor_str is not None and bool(str(factor_str).strip())
    has_offset = offset_str is not None and bool(str(offset_str).strip())
    factor = parse_numeric(factor_str, default=math.nan if reject_invalid and has_factor else 1.0)
    offset = parse_numeric(offset_str, default=math.nan if reject_invalid and has_offset else 0.0)
    if reject_invalid and not (math.isfinite(factor) and math.isfinite(offset)):
        raise ValueError("Non-finite or invalid scaling coefficient")
    try:
        exponent = parse_numeric(scale_factor_str or 0, default=math.nan)
        scale_val = int(exponent)
        if abs(scale_val) > 100 or (reject_invalid and not float(exponent).is_integer()):
            raise ValueError("ScaleFactor must be an integer in -100..100")
    except (ValueError, OverflowError) as exc:
        if reject_invalid:
            raise ValueError("Invalid scale exponent") from exc
        scale_val = 0

    try:
        val_a = factor * (10**scale_val)
        if reject_invalid and (not math.isfinite(val_a) or (val_a == 0 and factor != 0)):
            raise ValueError("Scaling coefficient out of range")
        coef_a = "1.000000" if not math.isfinite(val_a) else f"{val_a:.6f}"
        if val_a and float(coef_a) == 0:
            coef_a = str(val_a)
    except (OverflowError, ValueError):
        if reject_invalid:
            raise
        coef_a = "1.000000"

    try:
        coef_b = "0.000000" if not math.isfinite(offset) else f"{offset:.6f}"
        if offset and math.isfinite(offset) and float(coef_b) == 0:
            coef_b = str(offset)
    except (OverflowError, ValueError):
        coef_b = "0.000000"

    return coef_a, coef_b
