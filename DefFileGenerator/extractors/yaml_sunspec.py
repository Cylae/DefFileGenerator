#!/usr/bin/env python3
"""YAML (.yaml/.yml) and official SunSpec model_<id>.json bounded extraction."""

from __future__ import annotations

import importlib
import importlib.util
import json
import logging
import math
import os
from collections.abc import Iterator
from typing import Any

from .security import ExtractionError, _read_document_data
from .structured import _json_float, _json_register, _unique_json_fields

_MAX_SUNSPEC_GROUP_DEPTH = 32
_MAX_EXACT_FLOAT_INT = 1 << 53

_SUNSPEC_DEFAULT_SIZES: dict[str, int] = {
    "uint16": 1,
    "int16": 1,
    "sunssf": 1,
    "enum16": 1,
    "bitfield16": 1,
    "pad": 1,
    "uint32": 2,
    "int32": 2,
    "float32": 2,
    "acc32": 2,
    "enum32": 2,
    "bitfield32": 2,
    "ipaddr": 2,
    "eui48": 3,
    "uint64": 4,
    "int64": 4,
    "float64": 4,
    "acc64": 4,
    "bitfield64": 4,
    "ipv6addr": 8,
}

_SUNSPEC_TYPE_TO_WEBDYN: dict[str, str] = {
    "uint16": "U16",
    "int16": "I16",
    "sunssf": "I16",
    "enum16": "U16",
    "bitfield16": "U16",
    "uint32": "U32",
    "int32": "I32",
    "float32": "F32",
    "acc32": "U32",
    "enum32": "U32",
    "bitfield32": "U32",
    "uint64": "U64",
    "int64": "I64",
    "float64": "F64",
    "acc64": "U64",
    "bitfield64": "U64",
    "ipaddr": "IP",
    "ipv6addr": "IPV6",
    "eui48": "MAC",
}


def _parse_strict_int(value: Any, label: str) -> int:
    """Parse an integer while strictly rejecting booleans, non-integral/imprecise floats, and invalid text."""
    if isinstance(value, bool):
        raise ExtractionError(f"Boolean is not valid for {label}.")
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if not math.isfinite(value) or not value.is_integer() or abs(value) > _MAX_EXACT_FLOAT_INT:
            raise ExtractionError(
                f"Non-integer or imprecise float {value!r} is not valid for {label}."
            )
        return int(value)
    if isinstance(value, str):
        cleaned = value.strip()
        if not cleaned:
            raise ExtractionError(f"Empty value is not valid for {label}.")
        try:
            return int(cleaned, 0)
        except ValueError as exc:
            raise ExtractionError(f"Invalid integer for {label}: {value!r}") from exc
    raise ExtractionError(f"Invalid integer type for {label}: {type(value).__name__}")


def _require_string_keys(mapping: dict[Any, Any], context: str) -> None:
    for key in mapping:
        if not isinstance(key, str):
            raise ExtractionError(f"Expected string keys in {context}, got {type(key).__name__}.")


def is_sunspec_model_payload(data: Any) -> bool:
    """Return True when *data* matches the official SunSpec model_<id>.json schema."""
    if not isinstance(data, dict):
        return False
    group = data.get("group")
    if not isinstance(group, dict):
        return False
    return "id" in data or "points" in group or "groups" in group


def _parse_sunspec_symbols(
    raw_symbols: Any,
    raw_type: str,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Extract bit_allocations and enum_values from SunSpec point symbols."""
    if not isinstance(raw_symbols, list):
        return [], []

    type_low = raw_type.casefold()
    is_bitfield = type_low.startswith("bitfield")
    is_enum = type_low.startswith("enum")
    max_bits = 64 if "64" in type_low else (32 if "32" in type_low else 16)

    bit_allocations: list[dict[str, Any]] = []
    enum_values: list[dict[str, Any]] = []

    for sym in raw_symbols:
        if not isinstance(sym, dict):
            continue
        _require_string_keys(sym, "SunSpec symbol")
        sym_name = str(sym.get("name") or sym.get("label") or "").strip()
        sym_val = sym.get("value")
        if not sym_name or sym_val is None:
            continue

        if is_bitfield:
            bit_idx = _parse_strict_int(sym_val, f"SunSpec bitfield symbol {sym_name!r} value")
            if 0 <= bit_idx < max_bits:
                bit_allocations.append(
                    {
                        "start_bit": bit_idx,
                        "bit_length": 1,
                        "mask": f"0x{1 << bit_idx:04X}",
                        "name": sym_name,
                        "label": str(sym.get("label") or sym_name),
                    }
                )
        elif is_enum:
            if isinstance(sym_val, bool):
                raise ExtractionError(
                    f"Boolean is not valid for SunSpec enum symbol {sym_name!r} value."
                )
            enum_values.append(
                {
                    "value": sym_val,
                    "name": sym_name,
                    "label": str(sym.get("label") or sym_name),
                }
            )

    return bit_allocations, enum_values


def extract_sunspec_model_dict(
    data: dict[str, Any],
    *,
    default_base_address: int = 0,
    repeat_count_fallback: int = 1,
) -> list[dict[str, Any]]:
    """Extract ordered register rows from an official SunSpec model_<id>.json dictionary."""
    if not is_sunspec_model_payload(data):
        raise ExtractionError("Invalid SunSpec model JSON structure.")
    _require_string_keys(data, "SunSpec model")

    raw_model_id = data.get("id", 0)
    model_id = _parse_strict_int(raw_model_id, "SunSpec model id")
    if model_id < 0:
        raise ExtractionError(f"Negative SunSpec model id {model_id} is not valid.")

    raw_base = data.get("base_address", default_base_address)
    base_address = _parse_strict_int(raw_base, "SunSpec base_address")
    if base_address < 0 or base_address > 65535:
        raise ExtractionError(f"Out-of-range SunSpec base_address {base_address}.")

    rows: list[dict[str, Any]] = []
    sunssf_addresses: dict[str, str] = {}
    cursor = base_address
    total_rows_counter = [0]
    max_total_rows = 50_000

    def _walk_group(
        group: dict[str, Any],
        *,
        is_repeating: bool = False,
        repeat_index: int | None = None,
        group_name: str = "",
        _depth: int = 0,
    ) -> None:
        nonlocal cursor
        if _depth > _MAX_SUNSPEC_GROUP_DEPTH:
            raise ExtractionError(
                f"SunSpec group nesting exceeds maximum depth of {_MAX_SUNSPEC_GROUP_DEPTH}."
            )
        _require_string_keys(group, "SunSpec group")
        points = group.get("points") or []
        if not isinstance(points, list):
            raise ExtractionError("SunSpec group 'points' must be a list.")

        for pt in points:
            total_rows_counter[0] += 1
            if total_rows_counter[0] > max_total_rows:
                raise ExtractionError(
                    f"SunSpec model expansion exceeds maximum of {max_total_rows} points."
                )
            if not isinstance(pt, dict):
                raise ExtractionError("Expected a SunSpec point object.")
            _require_string_keys(pt, "SunSpec point")
            pt_name = str(pt.get("name") or "").strip()
            if not pt_name:
                raise ExtractionError("SunSpec point is missing required 'name'.")
            raw_type = str(pt.get("type") or "uint16").strip()
            type_low = raw_type.casefold()

            raw_size = pt.get("size")
            if raw_size is None:
                size = _SUNSPEC_DEFAULT_SIZES.get(type_low, 1)
            else:
                size = _parse_strict_int(raw_size, f"SunSpec point {pt_name!r} size")
            if size <= 0 or size > 4096:
                raise ExtractionError(f"Out-of-range size {size} for SunSpec point {pt_name!r}.")

            if "address" in pt and pt["address"] is not None:
                addr_val = _parse_strict_int(pt["address"], f"SunSpec point {pt_name!r} address")
            elif "offset" in pt and pt["offset"] is not None:
                pt_offset = _parse_strict_int(pt["offset"], f"SunSpec point {pt_name!r} offset")
                if pt_offset < 0:
                    raise ExtractionError(
                        f"Negative offset {pt_offset} is not valid for SunSpec point {pt_name!r}."
                    )
                addr_val = base_address + pt_offset
            else:
                addr_val = cursor
            if addr_val < 0 or addr_val > 65535:
                raise ExtractionError(
                    f"Out-of-range address {addr_val} for SunSpec point {pt_name!r}."
                )
            cursor = addr_val + size

            if type_low == "pad" or pt_name.casefold() == "pad":
                continue

            if type_low.startswith("string"):
                byte_len = size * 2
                webdyn_type = f"STR{byte_len}"
            else:
                webdyn_type = _SUNSPEC_TYPE_TO_WEBDYN.get(type_low, raw_type)

            display_name = str(pt.get("label") or pt_name).strip()
            symbol = (
                f"{pt_name}_{repeat_index}"
                if (is_repeating and repeat_index is not None)
                else pt_name
            )
            if is_repeating and repeat_index is not None:
                display_name = f"{display_name} #{repeat_index}"

            access = str(pt.get("access") or "R").strip().upper()
            if access not in {"R", "RO", "RW", "WO", "R/W", "W"}:
                access = "R"

            row: dict[str, Any] = {
                "Address": str(addr_val),
                "Name": display_name,
                "Symbol": symbol,
                "Type": webdyn_type,
                "RegisterType": "Holding Register",
                "Unit": str(pt.get("units") or "").strip(),
                "ReadWrite": access,
                "sunspec_model_id": model_id,
                "sunspec_type": raw_type,
            }
            if type_low.startswith("string"):
                row["Length"] = str(size * 2)
            if is_repeating and group_name:
                row["sunspec_repeating_group"] = group_name
                if repeat_index is not None:
                    row["sunspec_repeat_index"] = repeat_index

            if type_low == "sunssf":
                row["is_scale_factor"] = True
                row["sunssf_symbol"] = symbol
                sunssf_addresses[pt_name.casefold()] = str(addr_val)
                sunssf_addresses[symbol.casefold()] = str(addr_val)

            sf_val = pt.get("sf")
            if isinstance(sf_val, str):
                if sf_val.strip():
                    row["scale_factor_ref"] = sf_val.strip()
            elif sf_val is not None:
                sf_int = _parse_strict_int(sf_val, f"SunSpec point {pt_name!r} sf")
                row["ScaleFactor"] = str(sf_int)

            bit_allocs, enum_vals = _parse_sunspec_symbols(pt.get("symbols"), raw_type)
            if bit_allocs:
                row["bit_allocations"] = bit_allocs
                row["bitfield_symbols"] = {item["name"]: item["start_bit"] for item in bit_allocs}
            if enum_vals:
                row["enum_values"] = enum_vals
                row["enum_symbols"] = {item["value"]: item["name"] for item in enum_vals}

            rows.append(row)

        subgroups = group.get("groups") or []
        if not isinstance(subgroups, list):
            raise ExtractionError("SunSpec group 'groups' must be a list.")

        for sub in subgroups:
            if not isinstance(sub, dict):
                raise ExtractionError("Expected a SunSpec subgroup object.")
            sub_name = str(sub.get("name") or "group").strip()
            raw_count = sub.get("count")
            if isinstance(raw_count, bool):
                raise ExtractionError(f"Boolean is not valid for SunSpec group {sub_name!r} count.")
            if isinstance(raw_count, int) and raw_count >= 1:
                repeats = min(raw_count, 256)
                repeating_flag = repeats > 1 or sub.get("type") == "group"
            elif (isinstance(raw_count, int) and raw_count == 0) or (
                isinstance(raw_count, str) and raw_count.strip()
            ):
                repeats = max(1, min(repeat_count_fallback, 256))
                repeating_flag = True
            elif isinstance(raw_count, float) or (isinstance(raw_count, int) and raw_count < 0):
                raise ExtractionError(
                    f"Invalid count {raw_count!r} for SunSpec group {sub_name!r}."
                )
            else:
                repeats = 1
                repeating_flag = sub.get("type") == "group"

            if repeating_flag:
                for rep_idx in range(1, repeats + 1):
                    _walk_group(
                        sub,
                        is_repeating=True,
                        repeat_index=rep_idx,
                        group_name=sub_name,
                        _depth=_depth + 1,
                    )
            else:
                _walk_group(sub, is_repeating=False, group_name=sub_name, _depth=_depth + 1)

    _walk_group(data["group"], is_repeating=False, group_name=str(data["group"].get("name") or ""))

    for row in rows:
        sf_ref = row.get("scale_factor_ref")
        if isinstance(sf_ref, str) and sf_ref.casefold() in sunssf_addresses:
            row["scale_factor_address"] = sunssf_addresses[sf_ref.casefold()]

    return rows


def extract_from_sunspec_json(filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
    """Extract register rows from an official SunSpec model_<id>.json file."""
    if not os.path.exists(filepath):
        logging.error(f"SunSpec JSON file not found: {filepath}")
        return iter([])

    def _gen() -> Iterator[Iterator[dict[str, Any]]]:
        try:
            raw = _read_document_data(filepath)
            data = json.loads(
                raw.decode("utf-8-sig"),
                object_pairs_hook=_unique_json_fields,
                parse_float=_json_float,
            )
        except OSError as exc:
            raise ExtractionError(f"SunSpec JSON reading failed in {filepath}: {exc}") from exc
        except (ValueError, UnicodeError, RecursionError) as exc:
            raise ExtractionError(f"SunSpec JSON parsing failed in {filepath}: {exc}") from exc

        rows = extract_sunspec_model_dict(data)

        def _row_iter(items: list[dict[str, Any]] = rows) -> Iterator[dict[str, Any]]:
            yield from items

        yield _row_iter()

    return _gen()


def _extract_structured_mapping_rows(data: Any) -> Iterator[Iterator[dict[str, Any]]]:
    """Yield normalized register tables from a parsed YAML/JSON structure."""
    if is_sunspec_model_payload(data):
        rows = extract_sunspec_model_dict(data)

        def _sunspec_iter(items: list[dict[str, Any]] = rows) -> Iterator[dict[str, Any]]:
            yield from items

        yield _sunspec_iter()
        return

    section_map = [
        ("holding_registers", "3"),
        ("input_registers", "4"),
        ("coils", "1"),
        ("discrete_inputs", "2"),
    ]
    if isinstance(data, dict):
        _require_string_keys(data, "YAML root mapping")
        flat_list: Any = None
        for candidate_key in ("registers", "points", "items", "modbus"):
            if data.get(candidate_key):
                flat_list = data.get(candidate_key)
                break
        if flat_list and any(data.get(k) for k, _ in section_map):
            raise ExtractionError("Cannot mix flat registers and named banks")

        section_fc_dict = dict(section_map)
        bank_rows: list[dict[str, Any]] = []
        found_section = False
        for section_key, regs in data.items():
            fc_code = section_fc_dict.get(str(section_key))
            if fc_code is None:
                continue
            if regs is None:
                regs = []
            if not isinstance(regs, list):
                raise ExtractionError(f"Expected a list in YAML field {section_key}.")
            if regs:
                found_section = True
                for item in regs:
                    bank_rows.append(_json_register(item, fc_code))
        if found_section:

            def _bank_iter(items: list[dict[str, Any]] = bank_rows) -> Iterator[dict[str, Any]]:
                yield from items

            yield _bank_iter()
            return

        data = flat_list if flat_list is not None else data.get("registers", [])

    if not isinstance(data, list):
        raise ExtractionError("Expected a YAML register list or SunSpec model object.")

    flat_rows = [_json_register(item, None) for item in data]

    def _flat_iter(items: list[dict[str, Any]] = flat_rows) -> Iterator[dict[str, Any]]:
        yield from items

    yield _flat_iter()


_MAX_YAML_ALIASES = 256
_MAX_YAML_NODES = 100_000


def _safe_load_bounded_yaml(yaml_mod: Any, text: str) -> Any:
    """Load YAML via SafeLoader with strict alias and constructed-node bounds."""

    class _BoundedSafeLoader(yaml_mod.SafeLoader):  # type: ignore[misc]
        def __init__(self, stream: str) -> None:
            super().__init__(stream)
            self._alias_count = 0
            self._node_count = 0

        def compose_node(self, parent: Any, index: Any) -> Any:
            if self.check_event(yaml_mod.AliasEvent):
                self._alias_count += 1
                if self._alias_count > _MAX_YAML_ALIASES:
                    raise ExtractionError(f"YAML alias limit ({_MAX_YAML_ALIASES}) exceeded.")
            self._node_count += 1
            if self._node_count > _MAX_YAML_NODES:
                raise ExtractionError(f"YAML node limit ({_MAX_YAML_NODES}) exceeded.")
            return super().compose_node(parent, index)

        def construct_object(self, node: Any, deep: bool = False) -> Any:
            self._node_count += 1
            if self._node_count > _MAX_YAML_NODES:
                raise ExtractionError(f"YAML constructed node limit ({_MAX_YAML_NODES}) exceeded.")
            return super().construct_object(node, deep=deep)

    loader = _BoundedSafeLoader(text)
    try:
        return loader.get_single_data()
    finally:
        loader.dispose()


def extract_from_yaml(filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
    """Extract bounded register tables from a YAML (.yaml/.yml) document using yaml.safe_load."""
    if importlib.util.find_spec("yaml") is None:
        logging.error("PyYAML is required for YAML extraction.")
        return iter([])

    if not os.path.exists(filepath):
        logging.error(f"YAML file not found: {filepath}")
        return iter([])

    def yaml_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
        yaml_mod = importlib.import_module("yaml")
        try:
            raw_bytes = _read_document_data(filepath)
        except OSError as exc:
            raise ExtractionError(f"YAML reading failed in {filepath}: {exc}") from exc

        if b"\x00" in raw_bytes:
            raise ExtractionError("NUL characters are not valid in YAML input.")
        try:
            text = raw_bytes.decode("utf-8-sig")
        except UnicodeDecodeError as exc:
            raise ExtractionError(f"YAML UTF-8 decoding failed in {filepath}: {exc}") from exc

        try:
            data = _safe_load_bounded_yaml(yaml_mod, text)
        except yaml_mod.YAMLError as exc:
            raise ExtractionError(f"YAML parsing failed in {filepath}: {exc}") from exc

        if data is None:
            return
        yield from _extract_structured_mapping_rows(data)

    return yaml_tables_generator()
