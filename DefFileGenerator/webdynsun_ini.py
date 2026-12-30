"""
WebdynSun (Classic) Definition Exporter and Validator (.ini format).

Implements the official WebdynSun Gateway Specification (Version 2.0,
Sections 10.3-10.6):
  - `Modbus_RequestsTables={...}`: 10 semicolon-separated fields
    (reqIndex;reqName;reqReadFctCode;reqWriteFctCode;reqStartRegister;
     reqNbRegisters;reqEnableReading;reqEnableWriting;reqOption1;reqOption2)
  - `Modbus_VariablesTables={...}`: 12 semicolon-separated fields
    (varIndex;varReqIndex;varName;varType;varSigned;varPosition;
     varOption1;varOption2;coeffA;coeffB;unit;varAction)
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import re
import struct
from collections.abc import Mapping
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any

from DefFileGenerator.core.models import (
    MAX_DOCUMENT_INPUT_BYTES,
)
from DefFileGenerator.core.models import (
    UNREPRESENTABLE_CLASSIC_SWAPS as UNREPRESENTABLE_CLASSIC_SWAPS,
)
from DefFileGenerator.core.protocol_intel import VALID_BYTE_ORDERS, apply_byte_order
from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import (
    paths_refer_to_same_file,
    staged_text_output,
    version_ledger_path,
)

# Coalescing limit for neighboring variables. Larger individual values may
# use their own request within the 250-byte response limit.
MAX_WEBDYNSUN_READ_REGS = 32
MAX_WEBDYNSUN_REQUEST_REGS = 125

# Official WebdynSun varType mapping from WebdynSunPM Info3 codes
_SUNPM_TO_SUN_TYPE: dict[str, tuple[int, int, int]] = {
    # info3_upper: (varType, varSigned [1=signed, 2=unsigned], reg_count)
    "BITS": (1, 2, 1),
    "U8": (2, 2, 1),
    "U8_B": (2, 2, 1),
    "U8_W": (2, 2, 1),
    "U8_WB": (2, 2, 1),
    "I8": (2, 1, 1),
    "I8_B": (2, 1, 1),
    "I8_W": (2, 1, 1),
    "I8_WB": (2, 1, 1),
    "U16": (3, 2, 1),
    "U16_B": (4, 2, 1),
    "U16_W": (4, 2, 1),
    "U16_WB": (4, 2, 1),
    "I16": (3, 1, 1),
    "I16_B": (4, 1, 1),
    "I16_W": (4, 1, 1),
    "I16_WB": (4, 1, 1),
    "U32": (5, 2, 2),
    "U32_W": (6, 2, 2),
    "U32_B": (6, 2, 2),
    "U32_WB": (6, 2, 2),
    "I32": (5, 1, 2),
    "I32_W": (6, 1, 2),
    "I32_B": (6, 1, 2),
    "I32_WB": (6, 1, 2),
    "S32": (5, 1, 2),
    "S32_W": (6, 1, 2),
    "S32_B": (6, 1, 2),
    "S32_WB": (6, 1, 2),
    "F32": (7, 1, 2),
    "F32_W": (8, 1, 2),
    "F32_B": (8, 1, 2),
    "F32_WB": (8, 1, 2),
    "FLOAT32": (7, 1, 2),
    "FLOAT32_W": (8, 1, 2),
    "FLOAT32_WB": (8, 1, 2),
}

_VALID_SUN_ACTIONS = frozenset({"0", "1", "2", "4", "8"})
_TYPE64 = re.compile(r"[UIF]64(?:_(?:W|B|WB))?")
_SPLIT_PREFIX = "# SPLIT64 "


@dataclass
class _SunVar:
    orig_idx: str
    fc: int
    start_addr: int
    reg_count: int
    var_type: int
    var_signed: int
    bit_offset: int | None
    is_string: bool
    is_writable: bool
    name: str
    coeff_a: str
    coeff_b: str
    unit: str
    action: str
    split: dict[str, Any] | None = None


_INI_LINE_BREAK_RE = re.compile(r"[\r\n\x0b\x0c\x1c-\x1e\x85\u2028\u2029]+")


def _sanitize_ini_field(text: str) -> str:
    cleaned = (
        _INI_LINE_BREAK_RE.sub(" ", text).replace(";", ",").replace("{", "(").replace("}", ")")
    )
    cleaned = "".join(
        ch
        for ch in cleaned
        if (ord(ch) >= 32 and not (0x7F <= ord(ch) <= 0x9F)) and not (0xD800 <= ord(ch) <= 0xDFFF)
    )
    # Bracketed units and component prefixes are literal text inside a field.
    # A structural payload must never introduce a new line or section.
    value = cleaned.strip()
    if value.startswith("[") and (
        any(c in text for c in "{};")
        or _INI_LINE_BREAK_RE.search(text)
        or re.fullmatch(r"\[[A-Za-z_][A-Za-z_0-9.-]*\]", value)
    ):
        return "(" + value[1:].replace("]", ")", 1)
    return value


def _map_action_to_webdynsun(raw_action: str) -> str:
    act = raw_action.strip()
    if act in _VALID_SUN_ACTIONS:
        return act
    if act in {"9", "10"}:
        return "8"  # Alarm on change of status
    if act in {"3", "5", "6", "7", "11", "12"}:
        return "4"  # Instantaneous measurement fallback
    raise ValueError(f"Invalid WebdynSunPM action: {act!r}")


def _parse_addr_and_meta(
    raw_addr: str, dtype_u: str
) -> tuple[int, int, int, int, int | None, bool] | None:
    """Resolve (start_addr, reg_count, var_type, var_signed, bit_offset, is_string)."""
    parts = raw_addr.strip().split("_")
    if not all(re.fullmatch(r"[0-9]{1,10}", part) for part in parts):
        return None
    start_addr = int(parts[0])
    if not (0 <= start_addr <= 65535):
        return None

    if dtype_u in {"STRING", "STRING_W", "STRING_B", "STRING_WB", "RAW"} or re.fullmatch(
        r"STR[0-9]{1,10}", dtype_u
    ):
        if len(parts) > 2:
            return None
        implied = (
            None
            if dtype_u in {"STRING", "STRING_W", "STRING_B", "STRING_WB", "RAW"}
            else int(dtype_u[3:])
        )
        byte_len = int(parts[1]) if len(parts) == 2 else implied
        if not byte_len or (dtype_u == "RAW" and byte_len % 2):
            return None
        if implied is not None and implied != byte_len:
            return None
        reg_count = (byte_len + 1) // 2
        return start_addr, reg_count, 9, 2, None, True

    spec = _SUNPM_TO_SUN_TYPE.get(dtype_u)
    if spec is None:
        return None
    var_type, var_signed, reg_count = spec
    bit_offset: int | None = None
    if dtype_u == "BITS":
        if len(parts) != 3:
            return None
        bit_offset, width = int(parts[1]), int(parts[2])
        if not width or bit_offset + width > 16:
            return None
    elif len(parts) > 1 and not (var_type == 2 and len(parts) == 2 and parts[1] in {"0", "1"}):
        return None
    return start_addr, reg_count, var_type, var_signed, bit_offset, False


def _format_coeff(raw_val: str, default: str) -> str | None:
    s = raw_val.strip()
    if not s:
        return default
    if not re.fullmatch(r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?", s):
        return None
    try:
        exact = Decimal(s)
        value = float(s)
    except (ValueError, ArithmeticError):
        return None
    if not math.isfinite(value) or (value == 0 and not exact.is_zero()):
        return None
    compact = str(int(value)) if value.is_integer() else f"{value:g}"
    return compact if Decimal(compact) == exact else s


def _half_names(split: Mapping[str, Any]) -> tuple[str, str]:
    """Names in ascending wire address order, independent of byte swap."""
    high, low = split["high"], split["low"]
    return (low, high) if "_W" in split["type"] else (high, low)


def reassemble_split_value(split: Mapping[str, Any], values: Mapping[str, int]) -> int | float:
    """Restore the raw value from two unsigned Classic values before applying A and B."""
    dtype = split["type"]
    if not isinstance(dtype, str) or not _TYPE64.fullmatch(dtype):
        raise ValueError("Invalid 64-bit type")
    halves = [values.get(name) for name in _half_names(split)]
    data = bytearray()
    for half in halves:
        if type(half) is not int or not 0 <= half < (1 << 32):
            raise ValueError("Expected two unsigned 32-bit halves")
        data.extend(half.to_bytes(4, byteorder="big"))
    words = [data[i : i + 2] for i in range(0, 8, 2)]
    if "W" in dtype:
        words.reverse()
    if "B" in dtype:
        words = [word[::-1] for word in words]
    packed = b"".join(words)
    if dtype.startswith("F"):
        value = float(struct.unpack(">d", packed)[0])
        if not math.isfinite(value):
            raise ValueError("Non-finite floating point measurement")
        return value
    return int.from_bytes(packed, byteorder="big", signed=dtype.startswith("I"))


def read_split_metadata(text: str) -> list[dict[str, Any]]:
    """Only recognize pairs backed by a matching, read-only four-word request."""
    requests: set[tuple[str, ...]] = set()
    variables: set[tuple[str, ...]] = set()
    notes: list[str] = []
    section = ""
    for line in text.splitlines():
        if line.startswith(_SPLIT_PREFIX):
            notes.append(line[len(_SPLIT_PREFIX) :])
        elif line in {"Modbus_RequestsTables={", "Modbus_VariablesTables={", "}"}:
            section = line
        elif line and line[0].isdigit():
            fields = tuple(line.split(";"))
            if section == "Modbus_RequestsTables={" and len(fields) == 10:
                requests.add((fields[0], *fields[2:8]))
            elif section == "Modbus_VariablesTables={" and len(fields) == 12:
                variables.add(fields[1:])
    pairs = []
    seen_names: set[str] = set()
    seen_halves: set[str] = set()
    for note in notes:
        try:
            item = json.loads(note)
        except (ValueError, RecursionError):
            continue
        if not isinstance(item, dict) or not all(
            isinstance(item.get(key), str) and item[key]
            for key in ("index", "type", "name", "high", "low", "factor", "offset", "request", "fc")
        ):
            continue
        if (
            not _TYPE64.fullmatch(item["type"])
            or item["fc"] not in {"3", "4"}
            or type(item.get("address")) is not int
            or not 0 <= item["address"] <= 65532
            or item.get("action") not in ("0", "4")
            or not isinstance(item.get("unit"), str)
            or item["high"] == item["low"]
            or any(not _format_coeff(item[k], "") for k in ("factor", "offset"))
        ):
            continue
        req = item["request"]
        if (req, item["fc"], "0", str(item["address"]), "4", "1", "2") not in requests:
            continue
        high_name, low_name = _half_names(item)
        if (
            item["name"] in seen_names
            or high_name in seen_halves
            or low_name in seen_halves
            or item["name"] in seen_halves
            or high_name in seen_names
            or low_name in seen_names
        ):
            continue
        if all(
            (req, name, "5", "2", pos, "", "", "1", "0", "", item["action"]) in variables
            for name, pos in zip((high_name, low_name), ("1", "3"), strict=True)
        ):
            seen_names.add(item["name"])
            seen_halves.add(high_name)
            seen_halves.add(low_name)
            pairs.append(item)
    return pairs


def render_webdynsun_ini_from_rows(
    rows: list[list[str]],
    *,
    split_64bit: bool = False,
    compiler_layout: bool = False,
    diagnostics: list[dict[str, Any]] | None = None,
    max_gap: int = 0,
    max_read_regs: int = MAX_WEBDYNSUN_READ_REGS,
    sort_for_packing: bool = False,
    stats: dict[str, Any] | None = None,
) -> tuple[str, list[str]]:
    """
    Build WebdynSun .ini content from WebdynSunPM 11-column data rows.

    Returns (ini_text, skipped_diagnostics). Invalid scaling raises ValueError.
    With split_64bit, each counter gets one dedicated read and two raw U32 variables.
    The JSON comment retains signedness, byte/word order and post-assembly scaling.
    """
    if not (0 <= max_gap <= 32):
        raise ValueError(f"max_gap must be in 0..32, got {max_gap}")
    if not (1 <= max_read_regs <= MAX_WEBDYNSUN_REQUEST_REGS):
        raise ValueError(
            f"max_read_regs must be in 1..{MAX_WEBDYNSUN_REQUEST_REGS}, got {max_read_regs}"
        )

    expected_splits = sum(
        1 for row in rows if len(row) == 11 and _TYPE64.fullmatch(row[3].strip().upper())
    )
    if compiler_layout:
        if expected_splits and not split_64bit:
            raise ValueError("Classic conversion incomplete. Enable 64-bit splitting.")
        if any(
            len(row) > 3 and row[3].strip().upper() in UNREPRESENTABLE_CLASSIC_SWAPS for row in rows
        ):
            raise ValueError("Classic INI cannot represent this byte swap without data corruption")
        if (
            not expected_splits
            and split_64bit
            and any(
                len(row) == 11
                and (row[3] in ("I8", "U8") or (row[3] == "BITS" and row[1] in ("3", "4")))
                for row in rows
            )
        ):
            if diagnostics is not None:
                diagnostics.append(
                    {
                        "line": 0,
                        "code": "INI_FALLBACK_NO_SPLIT64",
                        "field": "ini",
                        "message": "Using legacy byte or bit selection on a map without counters.",
                    }
                )
            split_64bit = False

    parsed_vars: list[_SunVar] = []
    skipped: list[str] = []
    split_notes: list[str] = []
    # Reserve ordinary variable names regardless of packing or input order.
    occupied: set[str] = set()
    names: set[str] = set()
    if split_64bit:
        for number, row in enumerate(rows, start=1):
            if len(row) != 11:
                continue
            label = _sanitize_ini_field(row[5]) or f"Var_{number}"
            names.add(label)
            if not _TYPE64.fullmatch(row[3].strip().upper()):
                occupied.add(label)

    def skip(number: int, reason: str) -> None:
        skipped.append(reason)
        if diagnostics is not None:
            diagnostics.append({"line": number + 1, "code": "SKIPPED", "message": reason})

    for row_num, cols in enumerate(rows, start=1):
        if len(cols) != 11:
            skip(row_num, f"Row {row_num}: expected 11 columns, got {len(cols)}")
            continue
        orig_idx = cols[0].strip() or str(row_num)
        fc_raw = cols[1].strip()
        try:
            fc = int(fc_raw)
        except ValueError:
            skip(row_num, f"Row {row_num}: invalid function code '{fc_raw}'")
            continue
        if fc not in {1, 2, 3, 4}:
            skip(row_num, f"Row {row_num}: unsupported function code '{fc}'")
            continue

        raw_addr = cols[2].strip()
        dtype_u = cols[3].strip().upper()
        # Info4 may encode a wire order, or a reference to a dynamic scale factor.
        info4 = cols[4].strip()
        order = info4.upper()
        if order in VALID_BYTE_ORDERS:
            base, _, order_suffix = dtype_u.partition("_")
            canonical = {"S32": "I32", "FLOAT32": "F32"}.get(base, base)
            ordered = apply_byte_order(canonical, order)
            if (
                (order_suffix and dtype_u != base + ordered[len(canonical) :])
                or (canonical in {"U32", "I32", "F32"} and order in {"BADC", "DCBA"})
                or (canonical == "STRING" and order != "ABCD")
            ):
                skip(
                    row_num, f"Row {row_num}: Classic cannot preserve {dtype_u} with Info4 {order}"
                )
                continue
            dtype_u = ordered
        elif info4 and split_64bit:
            skip(row_num, f"Row {row_num}: Classic cannot preserve Info4 {info4}")
            continue
        name = _sanitize_ini_field(cols[5]) or f"Var_{row_num}"
        split = bool(split_64bit and _TYPE64.fullmatch(dtype_u) and fc in {3, 4})
        if compiler_layout and info4 and order not in VALID_BYTE_ORDERS:
            raise ValueError("Classic conversion incomplete. Resolve the scale reference first.")
        if compiler_layout and dtype_u == "BITS" and fc in {1, 2} and raw_addr.endswith("_0_16"):
            # IR v3 historically encoded a scalar coil with the default word mask.
            raw_addr = raw_addr.removesuffix("_0_16") + "_0_1"
        if (
            split_64bit
            and not split
            and (
                (
                    "_" in dtype_u
                    and not (
                        compiler_layout and dtype_u in {"F32_W", "I32_W", "U32_W", "U16_B", "I16_B"}
                    )
                )
                or dtype_u in {"I8", "U8"}
                or (dtype_u == "BITS" and (fc not in {1, 2} or not raw_addr.endswith("_0_1")))
            )
        ):
            skip(row_num, f"Row {row_num}: Classic cannot preserve {dtype_u} layout at {raw_addr}")
            continue
        meta = _parse_addr_and_meta(raw_addr, "U32" if split else dtype_u)
        if meta is None:
            skip(
                row_num,
                f"Skipped unsupported WebdynSun type/address: {name} | addr={raw_addr} | type={dtype_u}",
            )
            continue

        start_addr, reg_count, var_type, var_signed, bit_offset, is_string = meta
        if split:
            reg_count = 4
        elif fc in {1, 2} and var_type == 1 and bit_offset:
            start_addr += bit_offset
            bit_offset = 0
        if (
            not (0 <= start_addr <= 65535)
            or start_addr + reg_count > 65536
            or reg_count > MAX_WEBDYNSUN_REQUEST_REGS
        ):
            skip(
                row_num,
                f"Skipped WebdynSun request outside address or size bounds: "
                f"{name} | addr={raw_addr} | register count={reg_count}",
            )
            continue

        coeff_a = _format_coeff(cols[7], "1")
        coeff_b = _format_coeff(cols[8], "0")
        if coeff_a is None or coeff_b is None:
            raise ValueError(f"Row {row_num}: invalid WebdynSun scaling coefficient")

        action = _map_action_to_webdynsun(cols[10])
        is_writable = not split and action == "1" and fc in {1, 3}
        if is_writable and ((fc == 3 and reg_count > 123) or (fc == 1 and reg_count > 1)):
            skip(
                row_num,
                f"Skipped writable WebdynSun request exceeding write width bounds: "
                f"{name} | addr={raw_addr} | fc={fc} | register count={reg_count}",
            )
            continue
        unit = _sanitize_ini_field(cols[9])
        metadata = None
        if split:
            split_name = name
            high, low = f"{split_name}_HI", f"{split_name}_LO"
            suffix = row_num
            while split_name in occupied or high in names or low in names:
                split_name = f"{name}_{suffix}"
                suffix += 1
                high, low = f"{split_name}_HI", f"{split_name}_LO"
            occupied.update((split_name, high, low))
            names.update((split_name, high, low))
            # Never grant a partial write or enable a previously disabled measurement.
            action = "0" if action == "0" else "4"
            metadata = {
                "index": orig_idx,
                "name": split_name,
                "address": start_addr,
                "fc": str(fc),
                "type": dtype_u,
                "high": high,
                "low": low,
                "factor": coeff_a,
                "offset": coeff_b,
                "unit": unit,
                "action": action,
            }
        elif diagnostics is not None:
            if info4 and order not in VALID_BYTE_ORDERS:
                diagnostics.append(
                    {
                        "line": row_num + 1,
                        "code": "INI_UNSUPPORTED_INFO4",
                        "severity": "WARNING",
                        "message": f"Classic retains static coefficients only; Info4 {info4} is not applied",
                    }
                )
            diagnostics.append(
                {
                    "line": row_num + 1,
                    "code": "CONVERTED",
                    "type": dtype_u,
                    "name": name,
                    "address": start_addr,
                    "action": action,
                }
            )
        parsed_vars.append(
            _SunVar(
                orig_idx=orig_idx,
                fc=fc,
                start_addr=start_addr,
                reg_count=reg_count,
                var_type=var_type,
                var_signed=var_signed,
                bit_offset=bit_offset,
                is_string=is_string,
                is_writable=is_writable,
                name=name,
                coeff_a=coeff_a,
                coeff_b=coeff_b,
                unit=unit,
                action=action,
                split=metadata,
            )
        )

    requests_lines: list[str] = []
    variables_lines: list[str] = []
    read_requests = 0
    write_requests = 0
    total_words_polled = 0
    used_word_slots: set[tuple[int, int]] = set()

    ordered_vars = parsed_vars
    if sort_for_packing:
        packable = sorted(
            (v for v in parsed_vars if not v.is_writable and v.split is None and not v.is_string),
            key=lambda v: (v.fc, v.start_addr, v.bit_offset or 0, v.name),
        )
        dedicated = sorted(
            (v for v in parsed_vars if v.is_writable or v.split is not None or v.is_string),
            key=lambda v: (v.fc, v.start_addr, v.name),
        )
        ordered_vars = [*packable, *dedicated]

    req_idx = 0
    current_req: dict[str, Any] | None = None

    def _flush_req(req: dict[str, Any]) -> None:
        nonlocal read_requests, write_requests, total_words_polled
        r_idx = req["index"]
        r_fc = req["fc"]
        r_start = req["start"]
        r_count = req["end"] - r_start
        r_write_fc = req["write_fc"]
        en_write = 1 if r_write_fc else 2
        if r_write_fc:
            write_requests += 1
        else:
            read_requests += 1
        total_words_polled += r_count
        requests_lines.append(
            f"{r_idx};Req{r_idx};{r_fc};{r_write_fc};{r_start};{r_count};1;{en_write};;"
        )
        for v_idx, v in req["vars"]:
            for offset in range(v.reg_count):
                used_word_slots.add((v.fc, v.start_addr + offset))
            pos = (v.start_addr - r_start) + 1
            if v.fc in {1, 2} and v.var_type == 1 and v.bit_offset is not None:
                pos += v.bit_offset
            variables_lines.append(
                f"{v_idx};{r_idx};{v.name};{v.var_type};{v.var_signed};{pos};;;"
                f"{v.coeff_a};{v.coeff_b};{v.unit};{v.action}"
            )

    for item in ordered_vars:
        v_idx = len(variables_lines) + 1 + (len(current_req["vars"]) if current_req else 0)
        item_end = item.start_addr + item.reg_count
        if item.split is not None:
            if current_req is not None:
                _flush_req(current_req)
                current_req = None
            req_idx += 1
            read_requests += 1
            total_words_polled += 4
            for offset in range(4):
                used_word_slots.add((item.fc, item.start_addr + offset))
            item.split["request"] = str(req_idx)
            requests_lines.append(f"{req_idx};Req{req_idx};{item.fc};0;{item.start_addr};4;1;2;;")
            for part, half_name in enumerate(_half_names(item.split)):
                variables_lines.append(
                    f"{v_idx + part};{req_idx};{half_name};5;2;{1 + part * 2};;;1;0;;{item.action}"
                )
            split_notes.append(_SPLIT_PREFIX + json.dumps(item.split, separators=(",", ":")))
            if diagnostics is not None:
                diagnostics.append({"code": "SPLIT64", "split": item.split})
            continue
        if item.is_writable:
            if current_req is not None:
                _flush_req(current_req)
                current_req = None
            req_idx += 1
            write_fc = 5 if item.fc == 1 else (6 if item.reg_count == 1 else 16)
            _flush_req(
                {
                    "index": req_idx,
                    "fc": item.fc,
                    "start": item.start_addr,
                    "end": item_end,
                    "write_fc": write_fc,
                    "vars": [(v_idx, item)],
                }
            )
            continue

        can_append = False
        if current_req is not None and not current_req["is_string"] and not item.is_string:
            if current_req["fc"] == item.fc:
                new_start = min(current_req["start"], item.start_addr)
                new_end = max(current_req["end"], item_end)
                gap = max(0, item.start_addr - current_req["end"], current_req["start"] - item_end)
                if gap <= max_gap and (new_end - new_start) <= max_read_regs:
                    can_append = True
                    current_req["start"] = new_start
                    current_req["end"] = new_end
                    current_req["vars"].append((v_idx, item))

        if not can_append:
            if current_req is not None:
                _flush_req(current_req)
            req_idx += 1
            current_req = {
                "index": req_idx,
                "fc": item.fc,
                "start": item.start_addr,
                "end": item_end,
                "write_fc": 0,
                "is_string": item.is_string,
                "vars": [(v_idx, item)],
            }

    if current_req is not None:
        _flush_req(current_req)

    if stats is not None:
        req_count = len(requests_lines)
        var_count = len(variables_lines)
        used_words = len(used_word_slots)
        efficiency = (
            min(100.0, round(100.0 * used_words / total_words_polled, 1))
            if total_words_polled > 0
            else 100.0
        )
        stats.update(
            {
                "request_count": req_count,
                "read_requests": read_requests,
                "write_requests": write_requests,
                "variable_count": var_count,
                "split64_count": len(split_notes),
                "skipped_count": len(skipped),
                "total_words_polled": total_words_polled,
                "used_words": used_words,
                "packing_efficiency_pct": efficiency,
                "avg_vars_per_request": round(var_count / req_count, 2) if req_count else 0.0,
            }
        )

    header_notes = "".join(note + "\n" for note in split_notes)
    if skipped:
        safe_notes = [_INI_LINE_BREAK_RE.sub(" ", s).strip() for s in skipped[:25]]
        note_lines = "\n".join(f"# NOTE: {s}" for s in safe_notes)
        if len(skipped) > 25:
            note_lines += f"\n# NOTE: ... and {len(skipped) - 25} more skipped rows"
        header_notes += note_lines + "\n"

    content = (
        f"{header_notes}"
        "Modbus_RequestsTables={\n"
        "# reqIndex;reqName;reqReadFctCode;reqWriteFctCode;reqStartRegister;reqNbRegisters;reqEnableReading;reqEnableWriting;reqOption1;reqOption2\n"
        + ("\n".join(requests_lines) + "\n" if requests_lines else "")
        + "}\n\n"
        "Modbus_VariablesTables={\n"
        "# varIndex;varReqIndex;varName;varType;varSigned;varPosition;varOption1;varOption2;coeffA;coeffB;unit;varAction\n"
        + ("\n".join(variables_lines) + "\n" if variables_lines else "")
        + "}\n"
    )
    content = content.replace("\r\n", "\n").replace("\n", "\r\n")
    if compiler_layout and (skipped or len(read_split_metadata(content)) != expected_splits):
        raise ValueError("Classic conversion incomplete. Check skipped layouts and split records.")
    return content, skipped


def analyze_webdynsun_ini(ini_text: str) -> dict[str, Any]:
    """Compute request count, polled word span, and packing efficiency from WebdynSun .ini text."""
    requests: dict[int, tuple[int, int, int, int]] = {}
    used_word_slots: set[tuple[int, int]] = set()
    var_count = 0
    split64_count = 0
    skipped_count = 0
    section = ""

    for raw_line in ini_text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if line.startswith(_SPLIT_PREFIX):
            split64_count += 1
            continue
        if line.startswith("# NOTE:"):
            skipped_count += 1
            continue
        if line == "Modbus_RequestsTables={":
            section = "req"
            continue
        if line == "Modbus_VariablesTables={":
            section = "var"
            continue
        if line == "}":
            section = ""
            continue
        if line.startswith("#"):
            continue
        cols = line.split(";")
        if section == "req" and len(cols) == 10 and cols[0].isascii() and cols[0].isdigit():
            try:
                requests[int(cols[0])] = (int(cols[2]), int(cols[3]), int(cols[4]), int(cols[5]))
            except ValueError:
                continue
        elif section == "var" and len(cols) == 12 and cols[0].isascii() and cols[0].isdigit():
            var_count += 1
            try:
                req_id = int(cols[1])
                var_type = int(cols[3])
                pos = int(cols[5]) - 1
            except ValueError:
                continue
            if req_id in requests:
                fc, _, req_start, nb_regs = requests[req_id]
                if var_type == 9:
                    width = max(1, nb_regs - pos)
                elif var_type in {5, 6, 7, 8}:
                    width = 2
                else:
                    width = 1
                for offset in range(width):
                    used_word_slots.add((fc, req_start + pos + offset))

    req_count = len(requests)
    read_requests = sum(1 for _, write_fc, _, _ in requests.values() if write_fc == 0)
    write_requests = req_count - read_requests
    total_words_polled = sum(nb for _, _, _, nb in requests.values())
    used_words = len(used_word_slots)
    efficiency = (
        min(100.0, round(100.0 * used_words / total_words_polled, 1))
        if total_words_polled > 0
        else 100.0
    )
    return {
        "request_count": req_count,
        "read_requests": read_requests,
        "write_requests": write_requests,
        "variable_count": var_count,
        "split64_count": split64_count,
        "skipped_count": skipped_count,
        "total_words_polled": total_words_polled,
        "used_words": used_words,
        "packing_efficiency_pct": efficiency,
        "avg_vars_per_request": round(var_count / req_count, 2) if req_count else 0.0,
    }


def convert_sunpm_csv_to_webdynsun_ini(
    csv_path: Path,
    ini_path: Path,
    *,
    split_64bit: bool = False,
    compiler_layout: bool = False,
    diagnostics: list[dict[str, Any]] | None = None,
    optimize: bool = False,
    max_gap: int | None = None,
    max_read_regs: int | None = None,
    sort_for_packing: bool | None = None,
    stats: dict[str, Any] | None = None,
) -> tuple[bool, list[str]]:
    """Convert a WebdynSunPM 11-column CSV file to a WebdynSun .ini file atomically."""
    if Path(csv_path).is_file() and Path(csv_path).stat().st_size > MAX_DOCUMENT_INPUT_BYTES:
        raise ValueError(f"Source CSV exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes")
    ledger = version_ledger_path(ini_path)
    if paths_refer_to_same_file(str(csv_path), str(ini_path)) or (
        ledger is not None and paths_refer_to_same_file(str(csv_path), str(ledger))
    ):
        raise ValueError("Destination and version ledger must differ from the source CSV")
    with open(csv_path, encoding="utf-8-sig", newline="") as fp:
        reader = csv.reader(fp, delimiter=";", strict=True)
        header = next(reader, None)
        if header is None or len(header) != 11 or not Generator.valid_definition_header(header):
            raise ValueError(f"WebdynSunPM source must have an 11-column header: {csv_path}")
        data_rows = [row for row in reader if any(field.strip() for field in row)]
    if not data_rows:
        raise ValueError(f"WebdynSunPM source contains no registers: {csv_path}")
    for number, row in enumerate(data_rows, start=1):
        if len(row) != 11 or row[0] != str(number):
            raise ValueError(f"Row {number}: invalid WebdynSunPM row width or index")
        if row[6].strip().startswith("CMD_") and row[10].strip() not in {"0", "1"}:
            raise ValueError(f"Row {number}: invalid command action")
    eff_max_gap = max_gap if max_gap is not None else (4 if optimize else 0)
    eff_max_read = (
        max_read_regs
        if max_read_regs is not None
        else (64 if optimize else MAX_WEBDYNSUN_READ_REGS)
    )
    eff_sort = sort_for_packing if sort_for_packing is not None else optimize
    content, skipped = render_webdynsun_ini_from_rows(
        data_rows,
        split_64bit=split_64bit,
        compiler_layout=compiler_layout,
        diagnostics=diagnostics,
        max_gap=eff_max_gap,
        max_read_regs=eff_max_read,
        sort_for_packing=eff_sort,
        stats=stats,
    )
    if len(skipped) == len(data_rows) or (split_64bit and skipped):
        raise ValueError("Classic conversion incomplete, destination preserved")
    if split_64bit:
        validation = Generator().validate_csv_detailed(str(csv_path), strict=True)
        if not validation.is_valid:
            raise ValueError(validation.issues[0].message)
    valid, issues = _verify_ini_content(ini_path, content.encode("utf-8"))
    if not valid:
        raise ValueError(issues[0])
    with staged_text_output(str(ini_path), encoding="utf-8") as fp:
        fp.write(content)
    from DefFileGenerator.versioning import sync_versioning_for_output

    sync_versioning_for_output(ini_path)
    return True, skipped


def verify_webdynsun_ini(ini_path: Path) -> tuple[bool, list[str]]:
    """Validate structure and field invariants of a WebdynSun .ini definition file."""
    try:
        if ini_path.stat().st_size > MAX_DOCUMENT_INPUT_BYTES:
            return False, [
                f"{ini_path.name}: file exceeds maximum allowed size ({MAX_DOCUMENT_INPUT_BYTES} bytes)"
            ]
        raw = ini_path.read_bytes()
    except OSError as exc:
        return False, [f"Cannot read {ini_path.name}: {exc}"]
    return _verify_ini_content(ini_path, raw)


def _verify_ini_request_row(
    ini_name: str,
    line_no: int,
    cols: list[str],
    request_sizes: dict[int, int],
    issues: list[str],
) -> None:
    if len(cols) != 10:
        issues.append(f"{ini_name}:{line_no}: request row must have 10 fields")
        return
    try:
        r_idx = int(cols[0])
        r_fc = int(cols[2])
        write_fc = int(cols[3])
        r_start = int(cols[4])
        r_nb = int(cols[5])
    except ValueError:
        issues.append(f"{ini_name}:{line_no}: non-integer request field")
        return
    if r_idx <= 0 or r_idx in request_sizes:
        issues.append(f"{ini_name}:{line_no}: invalid or duplicate request index")
    request_sizes[r_idx] = r_nb
    if cols[6] not in {"1", "2"} or cols[7] not in {"1", "2"}:
        issues.append(f"{ini_name}:{line_no}: invalid request enable flag")
    bad_rw = (r_fc == 0 and cols[6] == "1") or (cols[7] == "2" and write_fc != 0)
    bad_write = cols[7] == "1" and (
        write_fc not in {5, 6, 15, 16}
        or (write_fc in {5, 6} and r_nb != 1)
        or (write_fc in {5, 15} and r_fc not in {0, 1})
        or (write_fc in {6, 16} and r_fc not in {0, 3})
        or (write_fc == 16 and r_nb > 123)
    )
    if bad_rw or bad_write:
        issues.append(f"{ini_name}:{line_no}: inconsistent read/write function or width")
    if r_fc not in {0, 1, 2, 3, 4}:
        issues.append(f"{ini_name}:{line_no}: invalid read FC {r_fc}")
    if not (0 <= r_start <= 65535):
        issues.append(f"{ini_name}:{line_no}: startRegister {r_start} out of bounds")
    if not (1 <= r_nb <= MAX_WEBDYNSUN_REQUEST_REGS):
        issues.append(
            f"{ini_name}:{line_no}: reqNbRegisters {r_nb} out of 1..{MAX_WEBDYNSUN_REQUEST_REGS}"
        )
    if r_start + r_nb > 65536:
        issues.append(f"{ini_name}:{line_no}: request spans beyond the address space")


def _verify_ini_variable_row(
    ini_name: str,
    line_no: int,
    cols: list[str],
    request_sizes: dict[int, int],
    variable_indices: set[int],
    issues: list[str],
) -> None:
    if len(cols) != 12:
        issues.append(f"{ini_name}:{line_no}: variable row must have 12 fields")
        return
    try:
        v_idx = int(cols[0])
        v_req = int(cols[1])
        v_type = int(cols[3])
        v_sign = int(cols[4])
        v_pos = int(cols[5])
    except ValueError:
        issues.append(f"{ini_name}:{line_no}: non-integer variable field")
        return
    if v_idx <= 0 or v_idx in variable_indices:
        issues.append(f"{ini_name}:{line_no}: invalid or duplicate variable index")
    variable_indices.add(v_idx)
    if v_req not in request_sizes:
        issues.append(f"{ini_name}:{line_no}: unknown varReqIndex {v_req}")
    elif v_pos + int(v_type in {5, 6, 7, 8}) > request_sizes[v_req]:
        issues.append(f"{ini_name}:{line_no}: variable exceeds request size")
    if _format_coeff(cols[8], "1") is None or _format_coeff(cols[9], "0") is None:
        issues.append(f"{ini_name}:{line_no}: invalid scaling coefficient")
    if v_type not in range(1, 11):
        issues.append(f"{ini_name}:{line_no}: invalid varType {v_type}")
    if v_sign not in {1, 2}:
        issues.append(f"{ini_name}:{line_no}: invalid varSigned {v_sign}")
    if v_pos < 1:
        issues.append(f"{ini_name}:{line_no}: invalid varPosition {v_pos}")
    if cols[11].strip() not in _VALID_SUN_ACTIONS:
        issues.append(f"{ini_name}:{line_no}: invalid varAction '{cols[11]}'")


def _verify_ini_content(ini_path: Path, raw: bytes) -> tuple[bool, list[str]]:
    issues: list[str] = []
    if raw.startswith(b"\xef\xbb\xbf"):
        issues.append(f"{ini_path.name}: contains prohibited UTF-8 BOM")
    remaining = raw.replace(b"\r\n", b"")
    if b"\r" in remaining or b"\n" in remaining:
        issues.append(f"{ini_path.name}: expected CRLF line endings")
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError as exc:
        return False, [f"{ini_path.name}: invalid UTF-8 ({exc})"]

    if "Modbus_RequestsTables={" not in text or "Modbus_VariablesTables={" not in text:
        issues.append(f"{ini_path.name}: missing Modbus_RequestsTables or Modbus_VariablesTables")
        return False, issues

    request_sizes: dict[int, int] = {}
    variable_indices: set[int] = set()
    seen_requests = seen_variables = False
    in_req = False
    in_var = False

    for line_no, line in enumerate(text.splitlines(), start=1):
        s = line.strip()
        if not s or s.startswith("#"):
            continue
        if s == "Modbus_RequestsTables={":
            if seen_requests or seen_variables:
                issues.append(f"{ini_path.name}:{line_no}: duplicate or misplaced request table")
            seen_requests = True
            in_req, in_var = True, False
            continue
        if s == "Modbus_VariablesTables={":
            if not seen_requests or in_req or seen_variables:
                issues.append(f"{ini_path.name}:{line_no}: unclosed, missing or duplicate table")
            seen_variables = True
            in_req, in_var = False, True
            continue
        if s == "}":
            if not (in_req or in_var):
                issues.append(f"{ini_path.name}:{line_no}: unexpected closing brace")
            in_req = in_var = False
            continue

        cols = s.split(";")
        if in_req:
            _verify_ini_request_row(ini_path.name, line_no, cols, request_sizes, issues)
        elif in_var:
            _verify_ini_variable_row(
                ini_path.name, line_no, cols, request_sizes, variable_indices, issues
            )
        else:
            issues.append(f"{ini_path.name}:{line_no}: unexpected content outside tables")
    if in_req or in_var or not request_sizes or not variable_indices:
        issues.append(f"{ini_path.name}: unclosed or empty table")
    if _SPLIT_PREFIX in text and len(read_split_metadata(text)) != sum(
        line.startswith(_SPLIT_PREFIX) for line in text.splitlines()
    ):
        issues.append(f"{ini_path.name}: invalid split register metadata")

    return len(issues) == 0, issues


def main() -> int:
    """Convert a complete SunPM file with the explicit, read-only Classic split policy."""
    parser = argparse.ArgumentParser(
        description="Convert a SunPM CSV to Classic INI with paired raw 64-bit halves."
    )
    parser.add_argument("source", type=Path)
    parser.add_argument("target", type=Path)
    parser.add_argument("--optimize", action="store_true", help="Enable gap-tolerant packing")
    parser.add_argument("--max-gap", type=int, default=None, help="Maximum coalescing gap (0..32)")
    parser.add_argument(
        "--max-read-regs", type=int, default=None, help="Maximum registers per read request"
    )
    args = parser.parse_args()
    events: list[dict[str, Any]] = []
    try:
        convert_sunpm_csv_to_webdynsun_ini(
            args.source,
            args.target,
            split_64bit=True,
            diagnostics=events,
            optimize=args.optimize,
            max_gap=args.max_gap,
            max_read_regs=args.max_read_regs,
        )
    except (OSError, ValueError, csv.Error) as exc:
        print(json.dumps({"success": False, "error": str(exc), "diagnostics": events}))
        return 1
    print(json.dumps({"success": True, "diagnostics": events}))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
