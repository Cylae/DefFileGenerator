"""Closed-loop CSV/INI pollers for the virtual Modbus lab."""

from __future__ import annotations

import csv
import json
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from DefFileGenerator.core.protocol_intel import VALID_BYTE_ORDERS, apply_byte_order
from DefFileGenerator.virtual_lab.register_codec import (
    _SPLIT64_PREFIX,
    _is_non_numeric_type,
    _parse_sunpm_address_details,
    _word_count_for_type,
    decode_registers,
    decode_typed_value,
)
from DefFileGenerator.virtual_lab.sim_client import (
    _open_modbus_socket,
    _read_bits_on_sock,
    _read_registers_on_sock,
)


def _sunpm_dtype(cols: Sequence[str]) -> str:
    dtype = cols[3].strip().upper()
    order = cols[4].strip().upper()
    if order in VALID_BYTE_ORDERS:
        return apply_byte_order(dtype, order, override=False)
    return dtype


def poll_sunpm_csv(
    csv_path: Path,
    host: str,
    port: int,
    unit_id: int = 1,
    timeout: float = 2.0,
    *,
    skip_non_numeric: bool = False,
    max_registers: int | None = None,
) -> dict[str, float | str]:
    """Poll live Modbus TCP values (FC01-FC04, all types) from a generated WebdynSunPM CSV."""
    text = csv_path.read_text(encoding="utf-8-sig")
    rows = [r for r in csv.reader(text.splitlines(), delimiter=";") if r and any(r)]
    if not rows or rows[0][0] != "Modbus":
        raise ValueError(f"Invalid WebdynSunPM header in {csv_path}")
    values: dict[str, float | str] = {}
    data_rows = rows[1 : 1 + max_registers] if max_registers is not None else rows[1:]

    active_items: list[
        tuple[int, str, str, float, float, int, int | None, int | None, int | None]
    ] = []
    for row_num, cols in enumerate(data_rows, start=2):
        if len(cols) != 11:
            raise ValueError(f"Row {row_num}: expected 11 columns, got {len(cols)}")
        action = int(cols[10] or "0")
        if action == 0:
            continue
        fc = int(cols[1])
        dtype = _sunpm_dtype(cols)
        if skip_non_numeric and (fc not in {3, 4} or _is_non_numeric_type(dtype)):
            continue
        label = cols[5].strip()
        coeff = float(cols[7] or "1")
        offset = float(cols[8] or "0")
        start_addr, bit_offset, bit_width, byte_len = _parse_sunpm_address_details(cols[2], dtype)
        active_items.append(
            (fc, dtype, label, coeff, offset, start_addr, bit_offset, bit_width, byte_len)
        )

    if not active_items:
        return values

    with _open_modbus_socket(host, port, timeout) as sock:
        trans_id = 1
        for (
            fc,
            dtype,
            label,
            coeff,
            offset,
            start_addr,
            bit_offset,
            bit_width,
            byte_len,
        ) in active_items:
            if fc in {1, 2}:
                bits, trans_id = _read_bits_on_sock(sock, unit_id, fc, start_addr, 1, trans_id)
                values[label] = float(bits[0]) * coeff + offset
                continue
            word_count = _word_count_for_type(dtype, bit_width, byte_len, bit_offset=bit_offset)
            words, trans_id = _read_registers_on_sock(
                sock, unit_id, fc, start_addr, word_count, trans_id
            )
            decoded = decode_typed_value(
                words,
                dtype,
                bit_offset=bit_offset,
                bit_width=bit_width,
                byte_len=byte_len,
            )
            if isinstance(decoded, str):
                values[label] = decoded
            else:
                values[label] = decoded * coeff + offset
    return values


def _decode_ini_variable(words: Sequence[int], var_type: int, var_signed: int) -> float:
    if var_type == 1:
        return float(words[0] & 0xFFFF)
    if var_type == 2:
        return decode_registers(words[:1], "I8" if var_signed == 1 else "U8")
    if var_type == 3:
        return decode_registers(words[:1], "I16" if var_signed == 1 else "U16")
    if var_type == 4:
        return decode_registers(words[:1], "I16_B" if var_signed == 1 else "U16_B")
    if var_type == 5:
        return decode_registers(words[:2], "I32" if var_signed == 1 else "U32")
    if var_type == 6:
        return decode_registers(words[:2], "I32_W" if var_signed == 1 else "U32_W")
    if var_type == 7:
        return decode_registers(words[:2], "F32")
    if var_type == 8:
        return decode_registers(words[:2], "F32_W")
    raise ValueError(f"Unsupported WebdynSun INI varType={var_type}")


def poll_webdynsun_ini(
    ini_path: Path,
    host: str,
    port: int,
    unit_id: int = 1,
    timeout: float = 2.0,
    *,
    skip_non_numeric: bool = False,
) -> dict[str, float]:
    """Poll live Modbus TCP registers (FC01-FC04) described by a generated WebdynSun Classic .ini."""
    text = ini_path.read_text(encoding="utf-8")
    requests_by_id: dict[int, tuple[int, int, int]] = {}
    section = ""
    raw_vars: list[list[str]] = []
    split_notes: list[dict[str, Any]] = []

    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith(_SPLIT64_PREFIX):
            split_notes.append(json.loads(stripped[len(_SPLIT64_PREFIX) :]))
            continue
        if stripped.startswith("Modbus_RequestsTables={"):
            section = "req"
            continue
        if stripped.startswith("Modbus_VariablesTables={"):
            section = "var"
            continue
        if stripped == "}":
            section = ""
            continue
        if section == "req":
            cols = stripped.split(";")
            if cols[0].isdigit():
                requests_by_id[int(cols[0])] = (int(cols[2]), int(cols[4]), int(cols[5]))
        elif section == "var":
            cols = stripped.split(";")
            if cols[0].isdigit():
                raw_vars.append(cols)

    active_vars: list[list[str]] = []
    needed_req_ids: set[int] = set()
    for cols in raw_vars:
        action = int(cols[11] or "0")
        if action == 0:
            continue
        var_type = int(cols[3])
        if skip_non_numeric and var_type not in {1, 2, 3, 4, 5, 6, 7, 8}:
            continue
        req_id = int(cols[1])
        req_meta = requests_by_id.get(req_id)
        if req_meta is None:
            continue
        if req_meta[0] not in {1, 2, 3, 4}:
            continue
        if skip_non_numeric and req_meta[0] not in {3, 4}:
            continue
        active_vars.append(cols)
        needed_req_ids.add(req_id)

    req_buffers: dict[int, list[int]] = {}
    if needed_req_ids:
        with _open_modbus_socket(host, port, timeout) as sock:
            trans_id = 1
            for req_id in sorted(needed_req_ids):
                fc, start_addr, reg_count = requests_by_id[req_id]
                if fc in {1, 2}:
                    req_buffers[req_id], trans_id = _read_bits_on_sock(
                        sock, unit_id, fc, start_addr, reg_count, trans_id
                    )
                else:
                    req_buffers[req_id], trans_id = _read_registers_on_sock(
                        sock, unit_id, fc, start_addr, reg_count, trans_id
                    )

    values: dict[str, float] = {}
    for cols in active_vars:
        req_id = int(cols[1])
        fc = requests_by_id[req_id][0]
        name = cols[2]
        var_type = int(cols[3])
        var_signed = int(cols[4])
        pos = int(cols[5]) - 1
        coeff_a = float(cols[8] or "1")
        coeff_b = float(cols[9] or "0")
        if fc in {1, 2}:
            bit_val = req_buffers[req_id][pos]
            values[name] = float(bit_val) * coeff_a + coeff_b
            continue
        if var_type not in {1, 2, 3, 4, 5, 6, 7, 8}:
            continue
        width = 1 if var_type in {1, 2, 3, 4} else 2
        buf = req_buffers[req_id][pos : pos + width]
        values[name] = _decode_ini_variable(buf, var_type, var_signed) * coeff_a + coeff_b

    from DefFileGenerator.webdynsun_ini import reassemble_split_value

    for note in split_notes:
        if str(note.get("action", "4")) == "0":
            continue
        hi = int(values[note["high"]])
        lo = int(values[note["low"]])
        raw64 = reassemble_split_value(note, {note["high"]: hi, note["low"]: lo})
        factor = float(note.get("factor", "1") or "1")
        offset = float(note.get("offset", "0") or "0")
        values[note["name"]] = raw64 * factor + offset

    return values
