"""Modbus type normalization, address parsing, offset math, and overlap detection."""

from __future__ import annotations

import bisect
import functools
import logging
import re
import unicodedata
from collections.abc import Callable
from typing import Any

from .models import (
    _ADDR_BITFIELD_MATCH_RE,
    _ADDR_CLEAN_BITFIELD_RE,
    _ADDR_STRING_MATCH_RE,
    _ASCII_BYTES_RE,
    _BYTE_SWAP_RE,
    _CANONICAL_TYPE_SET,
    _CLEAN_TYPE_RE,
    _COLLAPSE_WHITESPACE_RE,
    _COMMON_VALID_NUMERIC,
    _DIGIT_SPLIT_RE,
    _EXACT_REG_COUNTS,
    _MULTI_UNDERSCORE_RE,
    _SHORTHAND_TYPE_MAP,
    _STR_MATCH_RE,
    _TAG_BASE_RE,
    _VALID_IDENTIFIER,
    _VALID_SPECIAL_TYPES,
    _WORD_SWAP_RE,
    DEFAULT_BITS_REGISTER_WIDTH,
    MAX_MODBUS_ADDRESS,
    MIN_MODBUS_ADDRESS,
    MODBUS_COIL,
    MODBUS_DISCRETE,
    MODBUS_HOLDING,
    MODBUS_INPUT,
    MODBUS_VALID_INFO1,
    RE_ADDR_BITS,
    RE_ADDR_BYTE,
    RE_ADDR_INT,
    RE_ADDR_STRING,
    RE_COUNT_16_8,
    RE_COUNT_32,
    RE_COUNT_64,
    RE_TYPE_NUMERIC,
    RE_TYPE_STR_CONV,
    TYPE_SYNONYMS_COMPILED,
    RegisterEntry,
    _normalize_address_cached,
)

DEFAULT_REGISTER_TYPE_MAP: dict[str, str] = {
    "coil": MODBUS_COIL,
    "coils": MODBUS_COIL,
    "read coils": MODBUS_COIL,
    "0x01": MODBUS_COIL,
    "fc01": MODBUS_COIL,
    "fc1": MODBUS_COIL,
    "01": MODBUS_COIL,
    "1": MODBUS_COIL,
    "discrete input": MODBUS_DISCRETE,
    "discrete inputs": MODBUS_DISCRETE,
    "read discrete inputs": MODBUS_DISCRETE,
    "discrete register": MODBUS_DISCRETE,
    "discrete registers": MODBUS_DISCRETE,
    "discrete": MODBUS_DISCRETE,
    "0x02": MODBUS_DISCRETE,
    "fc02": MODBUS_DISCRETE,
    "fc2": MODBUS_DISCRETE,
    "02": MODBUS_DISCRETE,
    "2": MODBUS_DISCRETE,
    "holding register": MODBUS_HOLDING,
    "holding registers": MODBUS_HOLDING,
    "read holding registers": MODBUS_HOLDING,
    "holding": MODBUS_HOLDING,
    "0x03": MODBUS_HOLDING,
    "fc03": MODBUS_HOLDING,
    "fc3": MODBUS_HOLDING,
    "03": MODBUS_HOLDING,
    "0x16": MODBUS_HOLDING,
    "0x06": MODBUS_HOLDING,
    "fc06": MODBUS_HOLDING,
    "fc6": MODBUS_HOLDING,
    "06": MODBUS_HOLDING,
    "6": MODBUS_HOLDING,
    "0x10": MODBUS_HOLDING,
    "fc16": MODBUS_HOLDING,
    "fc10": MODBUS_HOLDING,
    "16": MODBUS_HOLDING,
    "10": MODBUS_HOLDING,
    "hr": MODBUS_HOLDING,
    "3": MODBUS_HOLDING,
    "input register": MODBUS_INPUT,
    "input registers": MODBUS_INPUT,
    "read input registers": MODBUS_INPUT,
    "input": MODBUS_INPUT,
    "ir": MODBUS_INPUT,
    "0x04": MODBUS_INPUT,
    "fc04": MODBUS_INPUT,
    "fc4": MODBUS_INPUT,
    "04": MODBUS_INPUT,
    "4": MODBUS_INPUT,
    "fc05": MODBUS_COIL,
    "fc5": MODBUS_COIL,
    "05": MODBUS_COIL,
    "5": MODBUS_COIL,
    "0x05": MODBUS_COIL,
    "fc15": MODBUS_COIL,
    "15": MODBUS_COIL,
    "0x0f": MODBUS_COIL,
    "0x15": MODBUS_COIL,
    "do": MODBUS_COIL,
    "di": MODBUS_DISCRETE,
}


@functools.lru_cache(maxsize=2048)
def normalize_type(dtype: Any) -> str:
    """Normalize arbitrary manufacturer data type descriptions into WebdynSunPM type codes."""
    if not dtype:
        return "U16"
    t = str(dtype).lower().strip()

    compact_t = _COLLAPSE_WHITESPACE_RE.sub("", t)
    if compact_t in ("str", "string"):
        return "STRING"
    if compact_t in ("string_w", "string_b", "string_wb"):
        return compact_t.upper()
    if compact_t in _CANONICAL_TYPE_SET:
        if compact_t.startswith("s"):
            return f"I{compact_t[1:]}".upper()
        return compact_t.upper()

    for _ in range(2):
        t = _DIGIT_SPLIT_RE.sub(r"\1\2", t)

    suffix = ""
    word_swap = _WORD_SWAP_RE.search(t) is not None
    byte_swap = _BYTE_SWAP_RE.search(t) is not None
    if "abcd" in t:
        suffix = ""
    elif "dcba" in t:
        suffix = "_WB"
    elif any(
        x in t
        for x in (
            "cdab",
            "low word first",
            "lsw first",
            "word reversed",
            "little endian word",
        )
    ):
        suffix = "_W"
    elif any(x in t for x in ("badc", "byte reversed")):
        suffix = "_B"
    elif "little endian" in t:
        suffix = "_WB"
    elif any(x in t for x in ["_wb", "big endian"]) or (word_swap and byte_swap):
        suffix = "_WB"
    elif byte_swap:
        suffix = "_B"
    elif word_swap:
        suffix = "_W"
    elif "swap" in t:
        suffix = "_WB"
    elif any(x in t for x in ["_b", "big"]):
        suffix = "_B"

    base_shorthand = _SHORTHAND_TYPE_MAP.get(compact_t)
    if base_shorthand:
        return (
            f"{base_shorthand}{suffix}"
            if base_shorthand in _COMMON_VALID_NUMERIC
            else base_shorthand
        )

    str_match = _STR_MATCH_RE.search(t)
    if str_match:
        return f"STR{str_match.group(1)}"
    ascii_match = _ASCII_BYTES_RE.search(t)
    if ascii_match:
        return f"STR{ascii_match.group(1)}"

    if t == "str":
        return "STRING"

    clean_bitfield_t = _ADDR_CLEAN_BITFIELD_RE.sub("", t).replace(" ", "")
    bitfield_match = _ADDR_BITFIELD_MATCH_RE.match(clean_bitfield_t)
    if bitfield_match:
        base_bf = f"U{bitfield_match.group(1)}"
        return f"{base_bf}{suffix}" if base_bf in _COMMON_VALID_NUMERIC else base_bf

    for pattern, replacement in TYPE_SYNONYMS_COMPILED:
        if pattern.search(t):
            return f"{replacement}{suffix}" if replacement in _COMMON_VALID_NUMERIC else replacement

    str_pattern_match = _ADDR_STRING_MATCH_RE.match(t)
    if str_pattern_match:
        return f"STR{str_pattern_match.group(1)}"

    if "string" in t:
        return "STRING"

    if t.startswith("str") and t[3:].isdigit():
        return t.upper()

    t = _CLEAN_TYPE_RE.sub("", t)
    return t.upper() if t else "U16"


def is_canonical_type(dtype: str) -> bool:
    """Return True only if *dtype* is a canonical WebdynSunPM type code."""
    if not dtype or not isinstance(dtype, str):
        return False
    dtype_upper = dtype.strip().upper()
    if not dtype_upper:
        return False
    if dtype_upper in _VALID_SPECIAL_TYPES:
        return True
    if RE_TYPE_NUMERIC.match(dtype_upper):
        return True
    str_match = RE_TYPE_STR_CONV.match(dtype_upper)
    if str_match:
        return len(str_match[1]) <= 10 and int(str_match[1]) > 0
    return False


def validate_type(dtype: str) -> bool:
    """Validate if a normalized data type string is recognized by WebdynSunPM."""
    if not dtype:
        return False
    dtype_upper = str(dtype).strip().upper()
    if not dtype_upper:
        return False
    if dtype_upper in _COMMON_VALID_NUMERIC or dtype_upper in _VALID_SPECIAL_TYPES:
        return True
    if not any(c.isalnum() for c in dtype_upper):
        return False
    str_conv_match = RE_TYPE_STR_CONV.match(dtype_upper)
    if str_conv_match and (len(str_conv_match[1]) > 10 or int(str_conv_match[1]) <= 0):
        return False
    norm_upper = normalize_type(dtype_upper)
    norm_str_match = RE_TYPE_STR_CONV.match(norm_upper)
    if norm_str_match:
        return len(norm_str_match[1]) <= 10 and int(norm_str_match[1]) > 0
    return (
        bool(RE_TYPE_NUMERIC.match(dtype_upper))
        or bool(str_conv_match)
        or norm_upper in _COMMON_VALID_NUMERIC
        or norm_upper in _VALID_SPECIAL_TYPES
        or bool(RE_TYPE_NUMERIC.match(norm_upper))
    )


def normalize_address_val(addr_part: Any) -> str:
    """Convert varied address representations (hex, range, commas) into clean decimal."""
    if isinstance(addr_part, bool):
        return ""
    if isinstance(addr_part, int):
        return str(addr_part)
    try:
        s = str(addr_part).strip()
    except Exception:
        return ""
    if not s:
        return ""
    if s.isascii() and s.isdigit() and (s == "0" or not s.startswith("0")):
        return s
    return _normalize_address_cached(s)


def get_register_count(dtype: str, address: str) -> int:
    """Compute how many 16-bit Modbus registers are occupied by the given data type."""
    if not dtype or not str(dtype).strip():
        return 1
    raw_upper = str(dtype).strip().upper()
    count = _EXACT_REG_COUNTS.get(raw_upper)
    if count is not None:
        return count
    norm_upper = normalize_type(raw_upper)
    count = _EXACT_REG_COUNTS.get(norm_upper)
    if count is not None:
        return count
    for check in (raw_upper, norm_upper):
        if RE_COUNT_16_8.match(check):
            return 1
        elif RE_COUNT_32.match(check):
            return 2
        elif RE_COUNT_64.match(check):
            return 4
    if (
        norm_upper in ("STRING", "RAW")
        or norm_upper.startswith("STR")
        or raw_upper in ("STRING", "RAW")
        or raw_upper.startswith("STR")
    ):
        try:
            if "_" in address:
                str_len = int(address.split("_")[1])
                if str_len <= 0:
                    return 0
                return (str_len + 1) // 2
        except (IndexError, ValueError):
            pass
        for check in (norm_upper, raw_upper):
            match_str = RE_TYPE_STR_CONV.match(check)
            if match_str:
                try:
                    str_len = int(match_str.group(1))
                    if str_len <= 0:
                        return 0
                    return (str_len + 1) // 2
                except ValueError:
                    pass
        return 0
    return 1


_STRING_LIKE_TYPES: frozenset[str] = frozenset(
    {"STRING", "STRING_W", "STRING_B", "STRING_WB", "RAW"}
)


def validate_address(address: Any, dtype: str, strict: bool = True) -> bool:
    """Validate address syntax and Modbus address boundary (0..65535)."""
    if address is None:
        return False
    addr_str = str(address).strip()
    dtype_upper = dtype.strip().upper()
    declared_length = RE_TYPE_STR_CONV.match(dtype_upper)
    if declared_length:
        dtype_upper = "STRING"

    if dtype_upper in _STRING_LIKE_TYPES:
        is_valid_format = RE_ADDR_STRING.match(addr_str) is not None
        if not is_valid_format and not strict and RE_ADDR_INT.match(addr_str) is not None:
            is_valid_format = True
    elif dtype_upper == "BITS":
        is_valid_format = RE_ADDR_BITS.match(addr_str) is not None
    elif dtype_upper.startswith(("U8", "I8")):
        is_valid_format = (
            RE_ADDR_INT.match(addr_str) is not None or RE_ADDR_BYTE.match(addr_str) is not None
        )
    else:
        is_valid_format = RE_ADDR_INT.match(addr_str) is not None

    if not is_valid_format:
        return False

    try:
        parts = addr_str.split("_")
        base_addr = int(normalize_address_val(parts[0]))
        if base_addr < MIN_MODBUS_ADDRESS:
            logging.warning(f"Address {base_addr} cannot be negative (min: {MIN_MODBUS_ADDRESS})")
            return False
        if base_addr > MAX_MODBUS_ADDRESS:
            logging.warning(
                f"Address {base_addr} is out of Modbus range ({MIN_MODBUS_ADDRESS}-{MAX_MODBUS_ADDRESS})"
            )
            if strict:
                return False

        if dtype_upper in _STRING_LIKE_TYPES and len(parts) > 1:
            str_len = int(parts[1])
            if declared_length and int(declared_length[1]) != str_len:
                return False
            if str_len <= 0:
                logging.warning(f"{dtype_upper} address '{address}' must have positive byte length")
                return False
            if dtype_upper == "RAW" and str_len % 2:
                logging.warning(f"RAW address '{address}' byte length must be a multiple of 2")
                return False

        if dtype_upper == "BITS":
            start_bit = int(parts[1])
            bit_length = int(parts[2])
            if (
                bit_length <= 0
                or start_bit < 0
                or start_bit + bit_length > DEFAULT_BITS_REGISTER_WIDTH
            ):
                logging.warning(
                    f"BITS address '{address}' must describe a non-empty slice inside bits 0-15"
                )
                return False

        end_addr = base_addr + get_register_count(dtype_upper, addr_str) - 1
        if base_addr <= MAX_MODBUS_ADDRESS < end_addr:
            logging.warning(
                f"Address span {base_addr}-{end_addr} is out of Modbus range ({MIN_MODBUS_ADDRESS}-{MAX_MODBUS_ADDRESS})"
            )
            if strict:
                return False
    except (ValueError, IndexError):
        return False

    return True


def apply_address_offset(
    address: Any,
    offset: int,
    line_num: int | None = None,
    name: str | None = None,
) -> str:
    """Apply a numeric offset to base register address while preserving subfield suffixes."""
    if address is None or (isinstance(address, str) and not address.strip()):
        return ""
    if isinstance(address, bool):
        return ""
    if offset == 0 and isinstance(address, (int, str)):
        s_addr = str(address).strip()
        if "_" not in s_addr:
            norm = normalize_address_val(s_addr)
            if norm.isdigit():
                return norm

    parts = str(address).split("_")
    norm_base = normalize_address_val(parts[0])
    suffix_parts: list[str] = []
    for part in parts[1:]:
        p_clean = part.strip()
        if p_clean.isascii() and p_clean.isdigit():
            suffix_parts.append(p_clean.lstrip("0") or "0")
        elif re.fullmatch(r"(?:0[xX][0-9A-Fa-f]+|[0-9A-Fa-f]+[hH])", p_clean):
            suffix_parts.append(normalize_address_val(p_clean))
        else:
            suffix_parts.append(p_clean)
    norm_parts = [norm_base, *suffix_parts]
    try:
        base_addr = int(norm_parts[0]) + offset
        if base_addr < 0:
            msg = f"Address offset {offset} results in negative address {base_addr}"
            if name:
                msg += f" for '{name}'"
            if line_num:
                logging.warning(f"Line {line_num}: {msg}")
            else:
                logging.warning(msg)
        norm_parts[0] = str(base_addr)
    except (ValueError, IndexError):
        pass
    return "_".join(norm_parts)


def bit_slice(address: str, dtype: str) -> tuple[int, int] | None:
    """Extract (bit_start, bit_end) range for BITS and byte-addressed (U8/I8) types."""
    dtype_u = dtype.strip().upper()
    addr_clean = address.strip()
    if dtype_u == "BITS":
        try:
            _, start, length = addr_clean.split("_")
            bit_start = int(start)
            return bit_start, bit_start + int(length) - 1
        except (ValueError, IndexError):
            return None
    if dtype_u.startswith(("U8", "I8")) and "_" in addr_clean:
        try:
            _, byte_idx = addr_clean.split("_")
            b = int(byte_idx)
            if b == 0:
                return 0, 7
            elif b == 1:
                return 8, 15
        except (ValueError, IndexError):
            return None
    return None


def check_address_overlap(
    info1: str | RegisterEntry,
    address: Any = None,
    dtype: str = "",
    name: str = "",
    line_num: int = 0,
    address_usage: dict[str, dict[str, Any]] | None = None,
    warned_lines: set[tuple[int, int]] | None = None,
    *,
    log_warnings: bool = True,
    record_on_overlap: bool = True,
) -> bool:
    """Check for address collisions across registers using O(log N) interval bisect."""
    if isinstance(info1, RegisterEntry):
        entry = info1
        if isinstance(address, dict):
            address_usage = address
        if isinstance(dtype, set):
            warned_lines = dtype
        info1_val = str(entry.info1).strip()
        address_val = str(entry.address).strip()
        dtype_val = str(entry.dtype).strip()
        name_val = entry.name
        line_num_val = entry.line_num
    else:
        info1_val = str(info1).strip()
        address_val = str(address).strip() if address is not None else ""
        dtype_val = str(dtype).strip()
        name_val = str(name)
        line_num_val = int(line_num)

    if address_usage is None:
        address_usage = {}
    if warned_lines is None:
        warned_lines = set()

    try:
        addr_part = address_val.split("_")[0]
        start_addr = int(normalize_address_val(addr_part))
        reg_count = get_register_count(dtype_val, address_val)
        if reg_count <= 0:
            return False
        end_addr = start_addr + reg_count - 1

        if info1_val not in address_usage:
            address_usage[info1_val] = {"intervals": [], "max_len": 0}

        usage = address_usage[info1_val]
        intervals = usage["intervals"]
        max_len = usage["max_len"]

        is_subword = dtype_val.upper() == "BITS" or dtype_val.upper().startswith(("U8", "I8"))
        current_bits = bit_slice(address_val, dtype_val)
        overlap_detected = False

        idx = bisect.bisect_left(intervals, (start_addr, -1, -1, "", "", -1, -1))

        def slices_overlap(u_type: str, u_start: int, u_bit_start: int, u_bit_end: int) -> bool:
            u_is_subword = u_type == "BITS" or u_type.startswith(("U8", "I8"))
            if not (is_subword and u_is_subword and start_addr == u_start):
                return True
            if current_bits is None or u_bit_start < 0 or u_bit_end < 0:
                return True
            bit_start, bit_end = current_bits
            return max(bit_start, u_bit_start) <= min(bit_end, u_bit_end)

        for j in range(idx, len(intervals)):
            u_start, u_end, u_line, u_name, u_type, u_bit_start, u_bit_end = intervals[j]
            if u_start > end_addr:
                break
            if max(start_addr, u_start) <= min(end_addr, u_end):
                if not slices_overlap(u_type, u_start, u_bit_start, u_bit_end):
                    continue
                overlap_detected = True
                warn_key = (
                    (line_num_val, u_line) if line_num_val <= u_line else (u_line, line_num_val)
                )
                if warn_key not in warned_lines:
                    if log_warnings:
                        logging.warning(
                            f"Line {line_num_val}: Address overlap detected for '{name_val}' at {max(start_addr, u_start)}. Overlaps with '{u_name}' (Line {u_line})."
                        )
                    warned_lines.add(warn_key)
                break

        for j in range(-1 if overlap_detected else idx - 1, -1, -1):
            u_start, u_end, u_line, u_name, u_type, u_bit_start, u_bit_end = intervals[j]
            if start_addr - u_start > max_len:
                break
            if max(start_addr, u_start) <= min(end_addr, u_end):
                if not slices_overlap(u_type, u_start, u_bit_start, u_bit_end):
                    continue
                overlap_detected = True
                warn_key = (
                    (line_num_val, u_line) if line_num_val <= u_line else (u_line, line_num_val)
                )
                if warn_key not in warned_lines:
                    if log_warnings:
                        logging.warning(
                            f"Line {line_num_val}: Address overlap detected for '{name_val}' at {max(start_addr, u_start)}. Overlaps with '{u_name}' (Line {u_line})."
                        )
                    warned_lines.add(warn_key)
                break

        if overlap_detected and not record_on_overlap:
            return True

        b_start, b_end = current_bits if current_bits is not None else (-1, -1)
        bisect.insort(
            intervals,
            (
                start_addr,
                end_addr,
                line_num_val,
                name_val,
                dtype_val.upper(),
                b_start,
                b_end,
            ),
        )
        if reg_count > max_len:
            usage["max_len"] = reg_count

        return overlap_detected
    except (ValueError, IndexError):
        return False


def determine_info1(
    reg_type_str: str,
    line_num: int = 0,
    register_type_map: dict[str, str] | None = None,
    record_fn: Callable[..., None] | None = None,
) -> str:
    """Map a register type string to the Webdyn Info1 Modbus function code."""
    if reg_type_str is None:
        return MODBUS_HOLDING
    lt = str(reg_type_str).lower().strip()
    if not lt:
        return MODBUS_HOLDING
    if re.fullmatch(r"fc\d{3,}", lt) and line_num:
        if record_fn is not None:
            record_fn(line_num, "UNKNOWN_REGISTER_TYPE", "RegisterType", "Malformed function code")
        return MODBUS_HOLDING
    rmap = register_type_map if register_type_map is not None else DEFAULT_REGISTER_TYPE_MAP
    if lt in rmap:
        return rmap[lt]
    elif lt in MODBUS_VALID_INFO1:
        return lt

    if "0x02" in lt or "discrete" in lt or "fc02" in lt:
        return MODBUS_DISCRETE
    if "0x04" in lt or "input register" in lt or "read input" in lt or "fc04" in lt:
        return MODBUS_INPUT
    if "0x01" in lt or "coil" in lt or "fc01" in lt:
        return MODBUS_COIL
    if (
        "0x03" in lt
        or "0x16" in lt
        or "0x10" in lt
        or "0x06" in lt
        or "holding" in lt
        or "read holding" in lt
        or "fc03" in lt
        or "fc16" in lt
        or "fc10" in lt
        or "fc06" in lt
        or lt in ("register", "registre", "reg")
    ):
        return MODBUS_HOLDING

    if line_num:
        if record_fn is not None:
            record_fn(
                line_num,
                "UNKNOWN_REGISTER_TYPE",
                "RegisterType",
                f"Unknown register type {reg_type_str!r}, using holding register",
            )
        logging.warning(
            f"Line {line_num}: Unknown RegisterType '{reg_type_str}'. Defaulting to {MODBUS_HOLDING}."
        )
    return MODBUS_HOLDING


def process_name_and_tag(
    name: str,
    tag: str,
    line_num: int,
    seen_names: dict[str, int],
    seen_tags: dict[str, int],
    next_suffix: dict[str, int] | None = None,
    *,
    strict: bool = False,
    record_fn: Callable[..., None] | None = None,
) -> str:
    """Generate and deduplicate the Webdyn variable Tag from the register Name."""
    if name:
        if name in seen_names:
            if record_fn is not None:
                record_fn(
                    line_num,
                    "DUPLICATE_NAME",
                    "Name",
                    f"Name first used on line {seen_names[name]}",
                )
            logging.warning(
                f"Line {line_num}: Duplicate Name '{name}' detected. Previous at line {seen_names[name]}."
            )
        else:
            seen_names[name] = line_num

    if tag in seen_tags:
        if record_fn is not None:
            record_fn(line_num, "DUPLICATE_TAG", "Tag", f"Tag first used on line {seen_tags[tag]}")
        logging.warning(
            f"Line {line_num}: Duplicate Tag '{tag}' detected. Previous at line {seen_tags[tag]}."
        )
    if _VALID_IDENTIFIER.fullmatch(tag) and tag in seen_tags and (strict or next_suffix is None):
        if strict:
            raise ValueError(f"Line {line_num}: duplicate explicit tag {tag}")
        return tag
    if next_suffix is None:
        next_suffix = {}
    if not _VALID_IDENTIFIER.fullmatch(tag):
        normalized = unicodedata.normalize("NFKD", tag or name)
        ascii_name = "".join(ch for ch in normalized if not unicodedata.combining(ch))
        base_tag = _TAG_BASE_RE.sub("", ascii_name.lower().replace(" ", "_"))
        base_tag = _MULTI_UNDERSCORE_RE.sub("_", base_tag).strip("_")
        if not base_tag or not base_tag[0].isalpha():
            base_tag = f"v_{base_tag}" if base_tag else "var"
        tag = base_tag
    if tag in seen_tags:
        base_tag = tag
        for counter in range(next_suffix.get(base_tag, 1), len(seen_tags) + 2):
            tag = f"{base_tag}_{counter}"
            if tag not in seen_tags:
                next_suffix[base_tag] = counter + 1
                break
    seen_tags[tag] = line_num
    return tag
