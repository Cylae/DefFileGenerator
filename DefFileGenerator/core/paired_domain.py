"""Admission and exact arithmetic for hash-pinned, cross-gateway definitions."""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from decimal import Decimal, DecimalException, Inexact, localcontext
from typing import Any

from DefFileGenerator.semantics.metrology import validate_tag_metrology

WIDTH = {
    "BITS": 1,
    "I16": 1,
    "U16": 1,
    "I32": 2,
    "U32": 2,
    "F32": 2,
    "U64": 4,
    "I64": 4,
    "F64": 4,
    "acc64": 4,
    "sunssf": 1,
}
ORDERS = {1: ("ABCD", "BADC"), 2: ("ABCD", "CDAB"), 4: ("ABCD", "CDAB", "BADC", "DCBA")}
KEYS = frozenset(
    "id name fc address basis kind order gain divisor offset unit tag action write_fc count sentinels provenance".split()
)
OPTIONS = frozenset(("exponent", "scale_ref", "fixed_value", "enum", "excluded"))
_DECIMAL = re.compile(r"-?[0-9]{1,24}(?:\.[0-9]{1,24})?")
_IDENTIFIER = re.compile(r"[A-Za-z][A-Za-z0-9_.-]{0,95}")
_ALIASES = {"volts": "V", "volt": "V", "amperes": "A", "hertz": "Hz", "watts": "W", "Â°C": "degC"}


@dataclass(frozen=True, slots=True)
class Point:
    """One validated parent in PDU coordinates, before physical expansion."""

    id: str
    name: str
    fc: int
    address: int
    kind: str
    order: str
    factor: str
    offset: str
    unit: str
    tag: str
    action: int
    write_fc: int | None
    count: int
    source_kind: str = ""
    sentinels: tuple[str, ...] = ()


class InvalidPoint(ValueError):
    """Report the input ordinal without disclosing untrusted field contents."""

    def __init__(self, index: int, reason: str) -> None:
        self.index = index
        super().__init__(f"Point {index + 1} rejected. {reason}")


def checked_text(value: object, field: str, *, empty: bool = False) -> str:
    """Reject structural or formula characters instead of changing an identifier."""
    if not isinstance(value, str) or len(value) > 128 or (not value and not empty):
        raise ValueError(f"Invalid {field} length or type")
    normalized = unicodedata.normalize("NFKC", value)
    if (
        normalized.strip() != normalized
        or any(unicodedata.category(c)[0] == "C" or c in ';"{}[]\u2028\u2029' for c in normalized)
        or (
            normalized.startswith(("=", "+", "-", "@", "|", "%", "#"))
            and not (field == "unit" and value == "%")
        )
    ):
        raise ValueError(f"Unsafe {field}")
    return value


def normalize_address(literal: str, basis: str, fc: int) -> int:
    """Resolve the declared notation once, requiring agreement with the read space."""
    if type(fc) is not int or fc not in (1, 2, 3, 4):
        raise ValueError("Invalid read function")
    if not isinstance(literal, str) or not 1 <= len(literal) <= 6:
        raise ValueError("Invalid address length or type")
    if basis == "hex" and re.fullmatch("[0-9A-Fa-f]{1,4}", literal):
        return int(literal, 16)
    if not re.fullmatch("[0-9]+", literal):
        raise ValueError("Invalid address digits")
    if basis in ("pdu", "one"):
        value = int(literal) - int(basis == "one")
    elif basis in ("modicon5", "modicon6"):
        if len(literal) != int(basis[-1]) or literal[0] != "0143"[fc - 1]:
            raise ValueError("PLC reference width or function conflict")
        value = int(literal[1:]) - 1
    else:
        raise ValueError("Unsupported address basis")
    if not 0 <= value <= 65535:
        raise ValueError("Address outside PDU space")
    return value


def _number(value: object) -> Decimal:
    if not isinstance(value, str) or not _DECIMAL.fullmatch(value):
        raise ValueError("Expected a bounded plain decimal")
    return Decimal(value)


def _decimal_text(value: Decimal) -> str:
    if not value:
        return "0"
    text = format(value, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    if not _DECIMAL.fullmatch(text):
        raise ValueError("Coefficient exceeds the paired decimal limit")
    return text


def _sf(value: object) -> int:
    if type(value) is not int or not -10 <= value <= 10:
        raise ValueError("Expected a fixed sunssf in -10..10")
    return value


def _scale(row: dict[str, Any], rows: dict[str, dict[str, Any]]) -> tuple[str, str]:
    if row["kind"] == "sunssf":
        _sf(row.get("fixed_value"))
        if "scale_ref" in row or "exponent" in row or row["fc"] != 3 or row["order"] != "ABCD":
            raise ValueError("Invalid scaling on sunssf")
    elif "fixed_value" in row:
        raise ValueError("Fixed exponent belongs to a sunssf point")
    if "scale_ref" in row:
        ref = row["scale_ref"]
        if not isinstance(ref, str) or "exponent" in row or ref not in rows:
            raise ValueError("Missing or ambiguous scale reference")
        target = rows[ref]
        if target["kind"] != "sunssf" or "excluded" in target or "scale_ref" in target:
            raise ValueError("Scale reference must identify one available fixed sunssf")
        exponent = _sf(target.get("fixed_value"))
    else:
        exponent = _sf(row.get("exponent", 0))
    gain, divisor, offset = (_number(row[k]) for k in ("gain", "divisor", "offset"))
    if not gain or not divisor:
        raise ValueError("Zero gain or divisor")
    with localcontext() as ctx:
        ctx.prec = 96
        ctx.traps[Inexact] = True
        try:
            factor = gain.scaleb(exponent) / divisor
        except DecimalException as exc:
            raise ValueError("Coefficient cannot be represented exactly") from exc
    if row["kind"] in ("sunssf", "BITS") and (factor != 1 or offset):
        raise ValueError("A bit or exponent must retain its raw value")
    return _decimal_text(factor), _decimal_text(offset)


def _range_check(row: dict[str, Any], kind: str, count: int) -> None:
    bits = count * 16
    signed = kind.startswith("I")
    lower = -(1 << (bits - 1)) if signed else 0
    upper = 1 if kind == "BITS" else (1 << (bits - int(signed))) - 1
    labels = row.get("enum", {})
    sentinels = row["sentinels"]
    if (
        not isinstance(labels, dict)
        or len(labels) > 1024
        or not isinstance(sentinels, list)
        or len(sentinels) > 64
        or (kind.startswith("F") and (labels or sentinels))
    ):
        raise ValueError("Unsupported enum or sentinel metadata")
    seen = set()
    for label, number in labels.items():
        checked_text(label, "symbol")
        if type(number) is not int or not lower <= number <= upper or number in seen:
            raise ValueError("Repeated or out-of-range enum")
        seen.add(number)
    for entry in sentinels:
        if not isinstance(entry, str) or not re.fullmatch("-?[0-9]{1,20}", entry):
            raise ValueError("Expected decimal sentinel string")
        value = int(entry)
        if str(value) != entry or not lower <= value <= upper or value in seen:
            raise ValueError("Repeated or out-of-range sentinel")
        seen.add(value)


def checked_tag(tag: str, unit: str, kind: str, fc: int, action: int, name: str) -> None:
    """Require a safe, dimensionally consistent tag and access policy."""
    checked_text(tag, "tag", empty=True)
    if tag and not re.fullmatch("[A-Z][A-Z0-9_]{0,63}", tag):
        raise ValueError("Invalid script tag")
    if tag.startswith("CMD_") and action not in (0, 1):
        raise ValueError("Command tag must be writable or disabled")
    if not validate_tag_metrology(
        tag, unit=unit, dtype=kind, fc=fc, action=action, name=name
    ).is_valid:
        raise ValueError("Tag conflicts with the measurement or its access policy")
    if tag in ("E_TOT", "E_DAY", "E_EXP", "E_IMP") and unit not in ("Wh", "kWh", "MWh", "GWh"):
        raise ValueError("Energy tag has incompatible unit")


def _normalize(row: dict[str, Any], rows: dict[str, dict[str, Any]]) -> Point:
    fc = row["fc"]
    address = normalize_address(row["address"], row["basis"], fc)
    raw = row["kind"]
    if not isinstance(raw, str) or raw not in WIDTH:
        raise ValueError("Unsupported paired data type")
    count = WIDTH[raw]
    if type(row["count"]) is not int or row["count"] != count or address + count > 65536:
        raise ValueError("Type width or span outside register space")
    if (fc < 3) != (raw == "BITS"):
        raise ValueError("Bit and word function mismatch")
    order = row["order"]
    if order not in ORDERS[count] or (raw in ("BITS", "acc64") and order != "ABCD"):
        raise ValueError("Unrepresentable byte order")
    if raw == "acc64" and fc != 3:
        raise ValueError("SunSpec accumulator requires FC03")
    kind = {"acc64": "U64", "sunssf": "I16"}.get(raw, raw)
    action, write = row["action"], row["write_fc"]
    if type(action) is not int or action not in (0, 1, 2, 4, 8):
        raise ValueError("Unsupported paired action")
    if (count == 4 or raw == "sunssf") and action not in (0, 4):
        raise ValueError("Split or scale point requires read-only instantaneous or disabled action")
    if action == 1:
        expected = 5 if fc == 1 else 6 if count == 1 else 16
        if fc not in (1, 3) or type(write) is not int or write != expected:
            raise ValueError("Write function conflicts with register space or width")
    elif write is not None:
        raise ValueError("Unexpected write permission")
    factor, offset = _scale(row, rows)
    _range_check(row, kind, count)
    if raw == "sunssf" and str(row["fixed_value"]) in row["sentinels"]:
        raise ValueError("Unavailable scale factor")
    unit = checked_text(row["unit"], "unit", empty=True)
    unit = _ALIASES.get(unit, unit)
    name = checked_text(row["name"], "name")
    tag = checked_text(row["tag"], "tag", empty=True)
    checked_tag(tag, unit, kind, fc, action, name)
    if "excluded" in row and row["excluded"] not in ("reserved", "pad", "unimplemented", "variant"):
        raise ValueError("Unknown exclusion reason")
    if "excluded" not in row and re.fullmatch(
        r"(?:reserved?|pad(?:ding)?|dummy)(?:[ _-]*\d+)?", name, re.I
    ):
        raise ValueError("Reserved point requires explicit exclusion")
    return Point(
        row["id"],
        name,
        fc,
        address,
        kind,
        order,
        factor,
        offset,
        unit,
        tag,
        action,
        write,
        count,
        raw,
        tuple(row["sentinels"]),
    )


def plan_points(candidates: list[dict[str, Any]]) -> tuple[Point, ...]:
    """Fail closed on any invalid point, alias, excluded gap collision or dangling reference."""
    if not isinstance(candidates, list) or not 1 <= len(candidates) <= 50000:
        raise ValueError("Expected 1..50000 candidates")
    rows: dict[str, dict[str, Any]] = {}
    for i, row in enumerate(candidates):
        if not isinstance(row, dict) or not KEYS <= row.keys() <= KEYS | OPTIONS:
            raise InvalidPoint(i, "Missing or unrecognized point fields")
        key = row["id"]
        if not isinstance(key, str) or not _IDENTIFIER.fullmatch(key) or key in rows:
            raise InvalidPoint(i, "Missing, invalid or duplicate point identifier")
        rows[key] = row

    occupied: dict[tuple[int, int], int] = {}
    names: set[str] = set()
    tags: set[str] = set()
    points = []
    for i, row in enumerate(candidates):
        try:
            point = _normalize(row, rows)
            for address in range(point.address, point.address + point.count):
                slot = (point.fc, address)
                if slot in occupied:
                    raise ValueError(
                        f"Address overlap with point {occupied[slot] + 1} at FC{point.fc:02}/{address}"
                    )
                occupied[slot] = i
            if "excluded" in row:
                continue
            for suffix in ("", "_HI", "_LO") if point.count == 4 else ("",):
                label = unicodedata.normalize("NFKC", point.name + suffix).casefold()
                if label in names or len(label) > 128:
                    raise ValueError("Physical name conflict or excessive length")
                names.add(label)
            if point.tag:
                if point.tag in tags:
                    raise ValueError("Duplicate script tag")
                tags.add(point.tag)
            points.append(point)
        except ValueError as exc:
            raise InvalidPoint(i, str(exc)) from exc
    if not points:
        raise ValueError("No approved points")
    return tuple(sorted(points, key=lambda p: (p.fc, p.address, p.id)))


def decode_counter(
    point: Point, first: int, second: int, sentinels: tuple[str, ...] = ()
) -> Decimal:
    """Read two unsigned wire values in ascending address order, returning the scaled parent."""
    if point.kind not in ("U64", "I64") or point.order not in ORDERS[4] or point.count != 4:
        raise ValueError("A four-word integer is required")
    if any(type(n) is not int or not 0 <= n <= 0xFFFFFFFF for n in (first, second)):
        raise ValueError("Both raw halves must be unsigned 32-bit integers")
    wire = first.to_bytes(4, "big") + second.to_bytes(4, "big")
    words = [wire[i : i + 2] for i in range(0, 8, 2)]
    if point.order in ("CDAB", "DCBA"):
        words.reverse()
    if point.order in ("BADC", "DCBA"):
        words = [word[::-1] for word in words]
    raw = int.from_bytes(b"".join(words), "big", signed=point.kind == "I64")
    if point.source_kind == "acc64" and not 0 < raw < 1 << 63:
        raise ValueError("Unavailable SunSpec accumulator")
    if str(raw) in point.sentinels or str(raw) in sentinels:
        raise ValueError("Unavailable measurement")
    with localcontext() as ctx:
        ctx.prec = 96
        ctx.traps[Inexact] = True
        return raw * _number(point.factor) + _number(point.offset)
