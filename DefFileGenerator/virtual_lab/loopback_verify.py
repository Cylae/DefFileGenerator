"""CSV-to-unit synthesis and closed-loop definition verification."""

from __future__ import annotations

import csv
import ipaddress
import math
import re
from decimal import Decimal
from pathlib import Path
from typing import Any, NamedTuple

from DefFileGenerator.virtual_lab.definition_pollers import (
    _sunpm_dtype,
    poll_sunpm_csv,
    poll_webdynsun_ini,
)
from DefFileGenerator.virtual_lab.register_codec import (
    _SPLIT64_PREFIX,
    _apply_swap_for_encoding,
    _is_non_numeric_type,
    _parse_sunpm_address_details,
    _word_count_for_type,
    decode_registers,
    decode_typed_value,
    encode_f32,
    encode_f64,
    encode_i16,
    encode_i32,
    encode_i64,
    encode_ip,
    encode_ipv6,
    encode_mac,
    encode_raw,
    encode_string,
    encode_u16,
    encode_u32,
    encode_u64,
)
from DefFileGenerator.virtual_lab.sim_server import EquipmentUnit, VirtualModbusServer


def _encode_synthetic_raw(
    base_dtype: str,
    idx: int,
    bit_offset: int | None,
    bit_width: int | None,
    byte_len: int | None = None,
) -> tuple[float | str, list[int]]:
    if base_dtype == "U16":
        val = float(1000 + (idx % 50000))
        return val, encode_u16(int(val))
    if base_dtype == "I16":
        val = float(-(100 + (idx % 30000)))
        return val, encode_i16(int(val))
    if base_dtype == "U32":
        val = float(70000 + idx * 13)
        return val, encode_u32(int(val))
    if base_dtype in {"I32", "S32"}:
        val = float(-(70000 + idx * 13))
        return val, encode_i32(int(val))
    if base_dtype == "F32":
        val = float(round(123.5 + (idx % 1000) * 0.25, 2))
        return val, encode_f32(val)
    if base_dtype == "U64":
        val = float((1 << 33) + idx * 17)
        return val, encode_u64(int(val))
    if base_dtype in {"I64", "S64"}:
        val = float(-((1 << 33) + idx * 17))
        return val, encode_i64(int(val))
    if base_dtype == "F64":
        val = float(123456.75 + (idx % 1000) * 0.125)
        return val, encode_f64(val)
    if base_dtype == "BITS":
        b_off = bit_offset or 0
        b_wid = bit_width or 16
        total_bits = b_off + b_wid
        if b_wid >= 32:
            raw_slice = (0xA5A50000 + idx) & 0xFFFFFFFF
        else:
            mask = (1 << min(b_wid, 8)) - 1
            raw_slice = (idx % mask) + 1 if mask > 1 else 1
            raw_slice &= (1 << b_wid) - 1
        shifted = raw_slice << b_off
        if total_bits <= 16:
            return float(raw_slice), encode_u16(shifted & 0xFFFF)
        return float(raw_slice), encode_u32(shifted & 0xFFFFFFFF)
    if base_dtype == "U8":
        raw_b = 42 + (idx % 100)
        word = (raw_b << 8) if bit_offset == 0 else raw_b
        return float(raw_b), encode_u16(word)
    if base_dtype == "I8":
        raw_s = -(20 + (idx % 50))
        u_b = raw_s & 0xFF
        word = (u_b << 8) if bit_offset == 0 else u_b
        return float(raw_s), encode_u16(word)
    if base_dtype == "STRING" or (base_dtype.startswith("STR") and base_dtype[3:].isdigit()):
        eff_len = (
            int(base_dtype[3:])
            if (base_dtype.startswith("STR") and base_dtype[3:].isdigit() and byte_len is None)
            else (2 if byte_len is None else max(1, byte_len))
        )
        prefix = f"DFG_{idx:04d}_"
        text = (prefix * ((eff_len // len(prefix)) + 1))[:eff_len]
        return text, encode_string(text, eff_len)
    if base_dtype == "RAW":
        logical_len = 2 if byte_len is None else max(1, byte_len)
        raw_bytes = bytes(((idx * 17 + pos * 31) & 0xFF) for pos in range(logical_len))
        return raw_bytes.hex(), encode_raw(raw_bytes, logical_len)
    if base_dtype == "IP":
        ip_str = f"10.{(idx >> 8) & 0xFF}.{idx & 0xFF}.{(idx % 250) + 1}"
        return ip_str, encode_ip(ip_str)
    if base_dtype == "IPV6":
        ip6_str = str(ipaddress.IPv6Address((0xFD00 << 112) | idx))
        return ip6_str, encode_ipv6(ip6_str)
    if base_dtype == "MAC":
        mac_str = ":".join(
            f"{octet:02x}"
            for octet in (0x02, 0x00, 0xDF, (idx >> 8) & 0xFF, idx & 0xFF, (idx * 7) & 0xFF)
        )
        return mac_str, encode_mac(mac_str)
    raise ValueError(f"Unsupported type for loopback verification: {base_dtype}")


def _wire_word_masks(
    base_dtype: str,
    swap_suffix: str,
    word_count: int,
    bit_offset: int | None,
    bit_width: int | None,
) -> list[int]:
    if base_dtype == "BITS":
        b_off = bit_offset or 0
        b_wid = bit_width or 16
        mask = ((1 << b_wid) - 1) << b_off
        if word_count == 1:
            return _apply_swap_for_encoding([mask & 0xFFFF], swap_suffix)
        lo_mask = mask & 0xFFFF
        hi_mask = (mask >> 16) & 0xFFFF
        return _apply_swap_for_encoding([hi_mask, lo_mask], swap_suffix)
    if base_dtype in {"U8", "I8"}:
        mask = 0xFF00 if bit_offset == 0 else 0x00FF
        return _apply_swap_for_encoding([mask], swap_suffix)
    return [0xFFFF] * word_count


class SynthesizedUnit(NamedTuple):
    """Result of synthesizing a loopback EquipmentUnit from a WebdynSunPM CSV (+ optional INI)."""

    unit: EquipmentUnit
    expected_values: dict[str, float | str]
    bit_slice_labels: set[str]
    skipped_count: int


def build_unit_from_csv(
    csv_path: Path,
    ini_path: Path | None = None,
    *,
    unit_id: int = 1,
    max_registers: int | None = None,
    skip_non_numeric: bool = False,
) -> SynthesizedUnit:
    """Synthesize a loopback EquipmentUnit and expected decoded signals from a SunPM CSV."""
    text = csv_path.read_text(encoding="utf-8-sig")
    rows = [r for r in csv.reader(text.splitlines(), delimiter=";") if r and any(r)]
    if not rows or rows[0][0] != "Modbus":
        raise ValueError(f"Invalid WebdynSunPM header in {csv_path}")

    unit = EquipmentUnit(unit_id=unit_id, name=f"LoopbackDUT_{csv_path.stem}")
    claimed_bits: dict[tuple[int, int], int] = {}
    expected_values: dict[str, float | str] = {}
    bit_slice_labels: set[str] = set()
    skipped_count = 0

    data_rows = rows[1 : 1 + max_registers] if max_registers is not None else rows[1:]
    for idx, cols in enumerate(data_rows, start=1):
        if len(cols) != 11:
            continue
        action = int(cols[10] or "0")
        if action == 0:
            continue
        fc = int(cols[1])
        dtype = _sunpm_dtype(cols)
        if skip_non_numeric and (fc not in {3, 4} or _is_non_numeric_type(dtype)):
            continue
        base_dtype, _, swap_suffix = dtype.partition("_")
        label = cols[5].strip()
        coeff = float(cols[7] or "1")
        offset = float(cols[8] or "0")
        start_addr, bit_offset, bit_width, byte_len = _parse_sunpm_address_details(cols[2], dtype)

        if fc in {1, 2}:
            slot = (fc, start_addr)
            if claimed_bits.get(slot, 0) != 0:
                skipped_count += 1
                if label in expected_values and start_addr in unit.banks.get(fc, {}):
                    bit_val = float(unit.banks[fc][start_addr])
                    expected_values[label] = bit_val * coeff + offset
                continue
            claimed_bits[slot] = 0x1
            bit_val_int = idx % 2
            unit.set_bits(fc, start_addr, [bit_val_int])
            expected_values[label] = float(bit_val_int) * coeff + offset
            continue

        word_count = _word_count_for_type(dtype, bit_width, byte_len, bit_offset=bit_offset)
        slots = [(fc, start_addr + w) for w in range(word_count)]
        masks = _wire_word_masks(base_dtype, swap_suffix, word_count, bit_offset, bit_width)
        conflict = any(
            (claimed_bits.get(slot, 0) & mask) != 0 for slot, mask in zip(slots, masks, strict=True)
        )
        if conflict:
            skipped_count += 1
            if label in expected_values:
                bank = unit.banks.get(fc, {})
                if all(start_addr + w in bank for w in range(word_count)):
                    existing_words = [bank[start_addr + w] for w in range(word_count)]
                    decoded = decode_typed_value(
                        existing_words,
                        dtype,
                        bit_offset=bit_offset,
                        bit_width=bit_width,
                        byte_len=byte_len,
                    )
                    if isinstance(decoded, str):
                        expected_values[label] = decoded
                    else:
                        scaled = decoded * coeff + offset
                        if math.isfinite(scaled):
                            expected_values[label] = scaled
                        else:
                            expected_values.pop(label, None)
                else:
                    expected_values.pop(label, None)
                if (base_dtype == "BITS" and not (bit_offset == 0 and bit_width == 16)) or (
                    base_dtype in {"U8", "I8"} and bit_offset == 0
                ):
                    bit_slice_labels.add(label)
            continue

        raw_val, be_words = _encode_synthetic_raw(
            base_dtype, idx, bit_offset, bit_width, byte_len=byte_len
        )
        wire_words = _apply_swap_for_encoding(be_words, swap_suffix)
        bank = unit.banks.setdefault(fc, {})
        for slot, mask, w_val in zip(slots, masks, wire_words, strict=True):
            claimed_bits[slot] = claimed_bits.get(slot, 0) | mask
            bank[slot[1]] = (bank.get(slot[1], 0) & (~mask & 0xFFFF)) | (w_val & mask)

        if isinstance(raw_val, str):
            expected_values[label] = raw_val
        else:
            expected_values[label] = raw_val * coeff + offset

        if (base_dtype == "BITS" and not (bit_offset == 0 and bit_width == 16)) or (
            base_dtype in {"U8", "I8"} and bit_offset == 0
        ):
            bit_slice_labels.add(label)

    if ini_path is not None and ini_path.is_file():
        ini_text = ini_path.read_text(encoding="utf-8")
        section = ""
        for line in ini_text.splitlines():
            s = line.strip()
            if s == "Modbus_RequestsTables={":
                section = "req"
            elif s == "}":
                section = ""
            elif section == "req" and s and s[0].isdigit():
                r_cols = s.split(";")
                if len(r_cols) == 10:
                    r_fc = int(r_cols[2])
                    r_start = int(r_cols[4])
                    r_nb = int(r_cols[5])
                    if r_fc in {1, 2, 3, 4}:
                        bank = unit.banks.setdefault(r_fc, {})
                        for addr in range(r_start, r_start + r_nb):
                            bank.setdefault(addr, 0)

    return SynthesizedUnit(
        unit=unit,
        expected_values=expected_values,
        bit_slice_labels=bit_slice_labels,
        skipped_count=skipped_count,
    )


def _values_match(actual: float | str, expected: float | str) -> bool:
    if isinstance(expected, str):
        return isinstance(actual, str) and actual == expected
    if not isinstance(actual, (int, float)):
        return False
    tol = max(1e-3, abs(expected) * 1e-4)
    return math.isfinite(actual) and abs(actual - expected) <= tol


def _split_records(ini_text: str) -> dict[tuple[str, int, int, str], dict[str, Any]]:
    """Bind renamed counters to their CSV identities and validated Classic requests."""
    from DefFileGenerator.webdynsun_ini import read_split_metadata

    records: dict[tuple[str, int, int, str], dict[str, Any]] = {}
    if _SPLIT64_PREFIX not in ini_text:
        return records
    for note in read_split_metadata(ini_text):
        key = (note["index"], int(note["fc"]), note["address"], note["type"])
        name = note["name"]
        if note["high"] != name + "_HI" or note["low"] != name + "_LO":
            raise ValueError("SPLIT64 child names do not match the parent.")
        records[key] = note
    if len(records) != sum(
        line.lstrip().startswith(_SPLIT64_PREFIX) for line in ini_text.splitlines()
    ):
        raise ValueError("Invalid or ambiguous SPLIT64 metadata.")
    return records


def verify_definition_loopback(
    csv_path: Path,
    ini_path: Path | None = None,
    *,
    max_registers: int | None = 250,
    skip_non_numeric: bool = True,
    server: VirtualModbusServer | None = None,
    unit_id: int = 1,
) -> dict[str, Any]:
    """Verify CSV (and optional INI) round-trip values against a loopback VirtualModbusServer."""
    synth = build_unit_from_csv(
        csv_path,
        ini_path=ini_path,
        unit_id=unit_id,
        max_registers=max_registers,
        skip_non_numeric=skip_non_numeric,
    )
    expected_csv = synth.expected_values

    csv_text_all = csv_path.read_text(encoding="utf-8-sig")
    csv_rows_all = [r for r in csv.reader(csv_text_all.splitlines(), delimiter=";") if r and any(r)]
    data_rows_slice = (
        csv_rows_all[1 : 1 + max_registers] if max_registers is not None else csv_rows_all[1:]
    )
    skipped_non_numeric = (
        sum(
            1
            for cols in data_rows_slice
            if len(cols) == 11
            and int(cols[10] or "0") != 0
            and (int(cols[1]) not in {3, 4} or _is_non_numeric_type(cols[3].strip().upper()))
        )
        if skip_non_numeric
        else 0
    )

    # In WebdynSun Classic .ini without split_64bit=True, 64-bit CSV rows are omitted.
    # If an earlier <=32-bit row shares the same Name, polled_ini holds that earlier value.
    ini_fallback_expected: dict[str, float] = {}
    ini_label_by_csv_label: dict[str, str] = {}
    mismatches: list[str] = []
    if ini_path is not None and ini_path.is_file():
        from DefFileGenerator.webdynsun_ini import sanitize_ini_field

        ini_text = ini_path.read_text(encoding="utf-8")
        splits = _split_records(ini_text)
        note_lines = (
            [line for line in ini_text.splitlines() if line.startswith("# NOTE: ")]
            if not splits
            else []
        )
        genuine_skip_re = re.compile(r"^# NOTE: (?:Skipped |Row [1-9][0-9]*: )")
        legacy_skips = {line for line in note_lines if genuine_skip_re.match(line)}
        # Classic conversion writes at most 25 individual notes, then one summary.
        truncated_skips = False
        if len(note_lines) == 26 and all(genuine_skip_re.match(line) for line in note_lines[:25]):
            trunc_m = re.fullmatch(
                r"# NOTE: \.\.\. and ([1-9][0-9]*) more skipped rows", note_lines[25]
            )
            if trunc_m and 25 + int(trunc_m.group(1)) <= len(csv_rows_all) - 1:
                truncated_skips = True
        last_non64_by_label: dict[str, float] = {}
        final_is_unsplit64: set[str] = set()
        bank_u = synth.unit.banks
        for row_num, cols in enumerate(data_rows_slice, start=1):
            if len(cols) != 11 or int(cols[10] or "0") == 0:
                continue
            fc = int(cols[1])
            dtype = _sunpm_dtype(cols)
            base = dtype.split("_", 1)[0]
            label = cols[5].strip()
            ini_label = sanitize_ini_field(cols[5]) or f"Var_{row_num}"
            coeff = float(cols[7] or "1")
            offset = float(cols[8] or "0")
            if base in {"U64", "I64", "S64", "F64"}:
                skip_note = (
                    f"# NOTE: Skipped unsupported WebdynSun type/address: {ini_label}"
                    f" | addr={cols[2].strip()} | type={dtype}"
                )
                if skip_note in legacy_skips or (truncated_skips and row_num > 25):
                    final_is_unsplit64.add(label)
                    continue
                index = cols[0].strip() or str(row_num)
                note = splits.get((index, fc, int(cols[2]), dtype))
                if note is None or not re.fullmatch(
                    re.escape(ini_label) + r"(?:_[1-9][0-9]*)?", note["name"]
                ):
                    raise ValueError(f"SPLIT64 metadata does not match CSV row {row_num}.")
                # Numeric tolerance for decoded floats cannot validate the declared transform.
                if (
                    Decimal(note["factor"]) != Decimal(cols[7] or "1")
                    or Decimal(note["offset"]) != Decimal(cols[8] or "0")
                    or note["unit"] != sanitize_ini_field(cols[9])
                    or note["action"] != "4"
                ):
                    mismatches.append(
                        f"INI {label}: expected CSV scaling, unit and active SPLIT64 action"
                    )
                ini_label = note["name"]
            ini_label_by_csv_label[label] = ini_label
            final_is_unsplit64.discard(label)
            if skip_non_numeric and fc not in {3, 4}:
                continue
            if _is_non_numeric_type(dtype):
                continue
            start_addr, bit_offset, bit_width, byte_len = _parse_sunpm_address_details(
                cols[2], dtype
            )
            if fc in {1, 2}:
                if start_addr in bank_u.get(fc, {}):
                    last_non64_by_label[label] = float(bank_u[fc][start_addr]) * coeff + offset
            else:
                wc = _word_count_for_type(dtype, bit_width, byte_len, bit_offset=bit_offset)
                b = bank_u.get(fc, {})
                if all(start_addr + w in b for w in range(wc)):
                    words = [b[start_addr + w] for w in range(wc)]
                    val = decode_registers(words, dtype, bit_offset=bit_offset, bit_width=bit_width)
                    scaled = val * coeff + offset
                    if math.isfinite(scaled):
                        last_non64_by_label[label] = scaled
        for lbl in final_is_unsplit64:
            if lbl in last_non64_by_label:
                ini_fallback_expected[lbl] = last_non64_by_label[lbl]
        unsplit64_only_labels = final_is_unsplit64 - set(ini_fallback_expected)
    else:
        unsplit64_only_labels = set()

    ini_signals_verified = 0

    def _run_against(srv: VirtualModbusServer) -> None:
        nonlocal ini_signals_verified
        polled_csv = poll_sunpm_csv(
            csv_path,
            srv.host,
            srv.port,
            unit_id=unit_id,
            skip_non_numeric=skip_non_numeric,
            max_registers=max_registers,
        )
        for label, expected in expected_csv.items():
            if label not in polled_csv:
                mismatches.append(f"CSV missing signal {label!r}")
                continue
            actual = polled_csv[label]
            if not _values_match(actual, expected):
                mismatches.append(f"CSV {label}: expected {expected!r}, got {actual!r}")

        if ini_path is not None and ini_path.is_file():
            polled_ini = poll_webdynsun_ini(
                ini_path,
                srv.host,
                srv.port,
                unit_id=unit_id,
                skip_non_numeric=skip_non_numeric,
            )
            has_ini_expected = any(
                not isinstance(v, str) and lbl not in unsplit64_only_labels
                for lbl, v in expected_csv.items()
            )
            if has_ini_expected and not polled_ini:
                mismatches.append("INI polling returned 0 signals")
            for label, expected in expected_csv.items():
                if isinstance(expected, str) or label in unsplit64_only_labels:
                    continue
                ini_label = ini_label_by_csv_label.get(label, label)
                if ini_label not in polled_ini:
                    mismatches.append(f"INI missing expected signal {label!r}")
                    continue
                if label not in synth.bit_slice_labels:
                    ini_signals_verified += 1
                    ini_exp: float = ini_fallback_expected.get(label, expected)
                    actual = polled_ini[ini_label]
                    if not _values_match(actual, ini_exp):
                        mismatches.append(f"INI {label}: expected {ini_exp!r}, got {actual!r}")

    if server is None:
        with VirtualModbusServer({unit_id: synth.unit}) as owned_server:
            _run_against(owned_server)
    else:
        server.set_units({unit_id: synth.unit})
        _run_against(server)

    return {
        "passed": len(mismatches) == 0,
        "csv_signals_verified": len(expected_csv),
        "ini_signals_verified": ini_signals_verified,
        "skipped_non_numeric": skipped_non_numeric,
        "skipped_count": synth.skipped_count,
        "mismatches": mismatches[:25],
    }
