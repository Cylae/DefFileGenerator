"""Row parsing helpers for IR ingestion."""

from __future__ import annotations

from collections.abc import Mapping
from typing import Any

from DefFileGenerator.core.ir_types import (
    _BYTE_ORDER_SUFFIX_RE,
    _VALID_IR_DATA_TYPE_RE,
    ROLE_TO_DISCOVERY_ACTION,
    WEBDYN_ACTION_TO_ROLE,
    DiscoveryRole,
    IREndianness,
)
from DefFileGenerator.core.models import (
    ALLOWED_ACTIONS,
)
from DefFileGenerator.core.protocol_intel import (
    resolve_modicon_address_str,
)
from DefFileGenerator.core.types_and_addresses import (
    normalize_address_val,
    normalize_type,
)


def _extract_endianness_and_base_type(
    raw_type: str,
    explicit_byte_order: IREndianness | None = None,
) -> tuple[str, IREndianness]:
    """Split a Webdyn or vendor type token into (base_ir_type, endianness)."""
    cleaned = raw_type.strip()
    upper = cleaned.upper()

    inferred_endian: IREndianness | None = None
    suffix_match = _BYTE_ORDER_SUFFIX_RE.search(upper)
    if suffix_match:
        suf = suffix_match.group(1).upper()
        if suf == "W":
            inferred_endian = "CDAB"
        elif suf == "B":
            inferred_endian = "BADC"
        elif suf == "WB":
            inferred_endian = "DCBA"
    elif "DCBA" in cleaned.upper():
        inferred_endian = "DCBA"
    elif "BADC" in cleaned.upper():
        inferred_endian = "BADC"
    elif "CDAB" in cleaned.upper():
        inferred_endian = "CDAB"
    elif "ABCD" in cleaned.upper():
        inferred_endian = "ABCD"

    norm = normalize_type(cleaned)
    base = _BYTE_ORDER_SUFFIX_RE.sub("", norm).upper()
    if suffix_match and inferred_endian is None:
        inferred_endian = "ABCD"
    if not inferred_endian:
        norm_suffix = _BYTE_ORDER_SUFFIX_RE.search(norm)
        if norm_suffix:
            ns = norm_suffix.group(1).upper()
            inferred_endian = "CDAB" if ns == "W" else ("BADC" if ns == "B" else "DCBA")

    endian: IREndianness = inferred_endian or explicit_byte_order or "ABCD"
    if base.startswith("STR") and base != "STRING" and base[3:].isdigit():
        return base, endian
    if not _VALID_IR_DATA_TYPE_RE.fullmatch(base):
        base = "U16"
    return base, endian


def _parse_address_parts(
    raw_addr: str,
    base_type: str,
    address_convention: str,
) -> tuple[int, int | None, int | None, int | None]:
    """Parse (address, bit_offset, bit_width, byte_length) from raw or Webdyn address."""
    addr_work = raw_addr.strip()
    if address_convention != "none":
        addr_work, _ = resolve_modicon_address_str(addr_work, address_convention)

    parts = addr_work.split("_")
    norm_base = normalize_address_val(parts[0])
    base_addr = int(norm_base)
    bit_offset: int | None = None
    bit_width: int | None = None
    byte_length: int | None = None

    if base_type in {"BITS", "BITFIELD16"}:
        if len(parts) == 3:
            bit_offset = int(parts[1])
            bit_width = int(parts[2])
        else:
            bit_offset = 0
            bit_width = 16
    elif base_type in {"U8", "I8"} and len(parts) == 2 and parts[1] in {"0", "1"}:
        bit_offset = 0 if parts[1] == "0" else 8
        bit_width = 8
    elif base_type in {"STRING", "RAW"} or (base_type.startswith("STR") and base_type != "STRING"):
        if len(parts) == 2 and parts[1].isdigit():
            byte_length = int(parts[1])
        elif base_type.startswith("STR") and base_type[3:].isdigit():
            byte_length = int(base_type[3:])

    return base_addr, bit_offset, bit_width, byte_length


def _infer_action_and_role(
    raw_action: str,
    read_fc: int,
    tag: str,
    name: str,
    raw_access: str = "",
) -> tuple[str, DiscoveryRole, int, bool, int | None]:
    """Resolve (webdyn_action, discovery_role, discovery_action_code, is_writable, write_fc)."""
    act = raw_action.strip().upper()
    acc = raw_access.strip().upper()
    token = act or acc

    is_writable = False
    webdyn_action = "4"
    role: DiscoveryRole = "measurement"

    if token == "0":
        webdyn_action = "0"
        role = "reserved"
    elif token in {
        "1",
        "W",
        "WO",
        "WRITE",
        "WRITE-ONLY",
        "WRITE ONLY",
        "RW",
        "R/W",
        "READ/WRITE",
        "READ-WRITE",
    }:
        if read_fc in {1, 3}:
            webdyn_action = "1"
            role = "command" if tag.startswith("CMD_") else "param"
            is_writable = True
        else:
            webdyn_action = "4"
            role = "measurement"
    elif token == "9" or tag.startswith("ALARM_") or tag in {"FAULT_CODE", "ALARM"}:
        webdyn_action = "9"
        role = "alarm"
    elif token == "8":
        webdyn_action = "8"
        role = "param"
    elif token == "10":
        webdyn_action = "10"
        role = "param"
    elif token == "2":
        webdyn_action = "2"
        role = "measurement"
    elif token in ALLOWED_ACTIONS:
        webdyn_action = token
        role = WEBDYN_ACTION_TO_ROLE.get(token, "measurement")
    elif token in {"R", "RO", "READ", "READ-ONLY", "READ ONLY"}:
        if any(
            kw in name.lower()
            for kw in ("alarm", "fault", "error", "warning", "alert", "trip", "defaut", "défaut")
        ):
            webdyn_action = "9"
            role = "alarm"
        else:
            webdyn_action = "4"
            role = "measurement"
    else:
        if read_fc in {2, 4}:
            webdyn_action = "4"
            role = "measurement"
        elif tag.startswith("CMD_"):
            webdyn_action = "1"
            role = "command"
            is_writable = True
        else:
            webdyn_action = "4"
            role = "measurement"

    if is_writable and read_fc in {1, 3}:
        write_fc: int | None = 5 if read_fc == 1 else 6
    else:
        write_fc = None

    disc_code = ROLE_TO_DISCOVERY_ACTION[role]
    return webdyn_action, role, disc_code, is_writable, write_fc


def _pick_field(row: Mapping[str, Any], *keys: str, default: str = "") -> str:
    lower_map = {str(k).lower().strip(): v for k, v in row.items() if k is not None}
    for key in keys:
        val = lower_map.get(key.lower())
        if val is not None and str(val).strip() != "":
            return str(val).strip()
    return default
