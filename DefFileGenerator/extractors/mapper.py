#!/usr/bin/env python3
"""Table-to-Webdyn register mapping and cleaning pipeline."""

from __future__ import annotations

import itertools
import re
from collections.abc import Callable, Iterable, Iterator
from typing import Any

from DefFileGenerator.def_gen import Generator, peek_generator
from DefFileGenerator.knowledge_miner import (
    infer_action_code,
    infer_webdyn_tag,
)

from .columns import (
    _CODE_ALIASES,
    _JSON_FIELDS,
    COLUMN_MAPPING,
    NAME_INDICATOR_TERMS,
    NON_ADDRESS_COLUMN_TERMS,
    RE_CLEAN_WHITESPACE,
    RE_HEX_OR_DEC,
    _section_register_type,
    fuzzy_header_score,
    normalize_scaling,
)
from .security import MAX_HEADER_COLUMNS, ExtractionError


def map_and_clean(
    tables: Iterable[Iterable[dict[str, Any]]] | None,
    address_offset: int = 0,
    *,
    mapping: dict[str, str] | None = None,
    diagnostics: list[dict[str, Any]] | None = None,
    report_fn: Callable[[int, str, str, str], None] | None = None,
    fuzzy_score_fn: Callable[[str, Iterable[str]], float] | None = None,
    normalize_scaling_fn: Callable[[dict[str, Any], int], None] | None = None,
    canonical_tags: bool = False,
) -> Iterator[dict[str, Any]]:
    """
    Resolves table column roles and transforms extracted raw dictionaries into
    standard intermediate register dictionaries.

    Pipeline per table:
        1. Buffers first 50 rows to discover all distinct column headers.
        2. Resolves mapping using 3-stage priority:
           - Exact target field name match (case-insensitive)
           - Exact synonym match from COLUMN_MAPPING
           - Substring indicator match (with non-address guards)
        3. Checks that an Address column was resolved.
        4. Normalizes rows:
           - Collapses fragmented address whitespace.
           - Multiplies string register length by 2 when expressed as words.
           - Inverts Gain divisors into multiplication Factors (1 / Gain).
           - Applies address offsets.

    Args:
        tables: Stream of extracted tables (each table is an iterable of row dicts).
        address_offset: Global numerical offset to shift register addresses.

    Yields:
        dict[str, Any]: Normalized register dictionary ready for definition generation.
    """

    def _report(lno: int, code: str, field: str, message: str) -> None:
        if report_fn is not None:
            report_fn(lno, code, field, message)

    if type(address_offset) is not int or abs(address_offset) > 65535:
        raise ExtractionError("Invalid address offset")
    if not tables:
        return

    assigned_tags: set[str] = set()
    line = 1  # Logical data record, including the header at line one.

    for raw_table in tables:
        has_rows, table = peek_generator(raw_table)
        if not has_rows:
            continue
        iterator = iter(table)
        buffer = []
        try:
            for _ in range(50):
                buffer.append(next(iterator))
        except StopIteration:
            pass
        if not buffer:
            continue

        all_keys = list(
            dict.fromkeys(
                str(col) for r in buffer for col in r if col is not None and str(col).strip() != ""
            )
        )
        if len(all_keys) > MAX_HEADER_COLUMNS:
            raise ExtractionError(f"Table exceeds {MAX_HEADER_COLUMNS} column headings.")

        col_map = {}
        used_src_cols = set()

        # Apply explicit user mapping first
        for target, source in (mapping or {}).items():
            if source in all_keys:
                col_map[target] = source
                used_src_cols.add(source)

        detection_order = [
            "RegisterType",
            "Address",
            "Name",
            "Type",
            "Unit",
            "Action",
            "ReadWrite",
            "Tag",
            "Factor",
            "Gain",
            "Offset",
            "ScaleFactor",
            "Length",
            "StartBit",
            "HighByte",
            "LowByte",
        ]

        def _is_genuine_fc_column(col_name: str, rows_buf: list[dict[str, Any]]) -> bool:
            name_low = str(col_name).lower().strip()
            if any(
                explicit in name_low
                for explicit in (
                    "function code",
                    "code fonction",
                    "modbus function",
                    "modbus fc",
                    "fc code",
                    "fc no",
                    "fcno",
                    "fc",
                )
            ):
                return True
            fc_indicators = 0
            total_non_empty = 0
            for r in rows_buf:
                val = str(r.get(col_name, "") or "").strip().lower()
                if not val:
                    continue
                total_non_empty += 1
                if val in {
                    "1",
                    "2",
                    "3",
                    "4",
                    "5",
                    "6",
                    "16",
                    "0x01",
                    "0x02",
                    "0x03",
                    "0x04",
                    "0x05",
                    "0x06",
                    "0x10",
                } or any(
                    t in val
                    for t in (
                        "0x0",
                        "holding",
                        "input register",
                        "read coil",
                        "write coil",
                        "read discrete",
                    )
                ):
                    fc_indicators += 1
            return total_non_empty > 0 and (fc_indicators / total_non_empty) >= 0.5

        def _is_access_mode_column(
            col_name: str,
            rows_buf: list[dict[str, Any]],
            keys: list[Any],
        ) -> bool:
            has_format_col = any(
                str(k).lower().strip() in {"format", "data format", "data type", "datatype"}
                and k != col_name
                for k in keys
            )
            if not has_format_col:
                return False
            vals = [str(r.get(col_name, "") or "").strip().lower() for r in rows_buf]
            non_empty = [v for v in vals if v]
            if not non_empty:
                return False
            return all(
                v
                in {
                    "r",
                    "w",
                    "rw",
                    "r/w",
                    "ro",
                    "wo",
                    "read",
                    "write",
                    "read/write",
                    "read-only",
                    "write-only",
                }
                for v in non_empty
            )

        # Stage 1: Exact target-name match (case-insensitive and space-normalized)
        for target in detection_order:
            if target in col_map:
                continue
            target_low = target.lower()
            for src_col in all_keys:
                if src_col in used_src_cols:
                    continue
                src_str = str(src_col).lower().strip()
                src_clean = RE_CLEAN_WHITESPACE.sub("", src_str)
                if target == "RegisterType" and (
                    "function" in src_clean or "fonction" in src_clean
                ):
                    if not _is_genuine_fc_column(src_col, buffer):
                        continue
                if target == "Name" and ("function" in src_clean or "fonction" in src_clean):
                    if _is_genuine_fc_column(src_col, buffer):
                        continue
                if (
                    target == "Type"
                    and src_clean == "type"
                    and _is_access_mode_column(src_col, buffer, all_keys)
                ):
                    continue
                if src_str == target_low or src_clean == target_low:
                    col_map[target] = src_col
                    used_src_cols.add(src_col)
                    break

        # Stage 2: Pattern-based exact match from COLUMN_MAPPING
        for target in detection_order:
            if target in col_map:
                continue
            patterns = COLUMN_MAPPING.get(target, [target.lower()])
            clean_patterns = [RE_CLEAN_WHITESPACE.sub("", p) for p in patterns]
            for src_col in all_keys:
                if src_col in used_src_cols:
                    continue
                src_str = str(src_col).lower().strip()
                src_clean = RE_CLEAN_WHITESPACE.sub("", src_str)
                if target == "RegisterType" and (
                    "function" in src_clean or "fonction" in src_clean
                ):
                    if not _is_genuine_fc_column(src_col, buffer):
                        continue
                if target == "Name" and ("function" in src_clean or "fonction" in src_clean):
                    if _is_genuine_fc_column(src_col, buffer):
                        continue
                if (
                    target == "Type"
                    and src_clean == "type"
                    and _is_access_mode_column(src_col, buffer, all_keys)
                ):
                    continue
                if (
                    target == "ReadWrite"
                    and src_clean == "type"
                    and _is_access_mode_column(src_col, buffer, all_keys)
                ):
                    col_map[target] = src_col
                    used_src_cols.add(src_col)
                    break
                if src_str in patterns or src_clean in clean_patterns:
                    col_map[target] = src_col
                    used_src_cols.add(src_col)
                    break

        # Stage 3: Partial substring matches with non-address guards
        for target in detection_order:
            if target in col_map:
                continue
            if target == "Tag":
                continue
            patterns = COLUMN_MAPPING.get(target, [target.lower()])
            clean_patterns = [RE_CLEAN_WHITESPACE.sub("", p) for p in patterns]
            for src_col in all_keys:
                if src_col in used_src_cols:
                    continue
                src_low = str(src_col).lower().strip()
                src_clean = RE_CLEAN_WHITESPACE.sub("", src_low)

                if target == "RegisterType" and (
                    "function" in src_clean or "fonction" in src_clean
                ):
                    if not _is_genuine_fc_column(src_col, buffer):
                        continue
                if target == "Name" and ("function" in src_clean or "fonction" in src_clean):
                    if _is_genuine_fc_column(src_col, buffer):
                        continue

                # Guard: If column contains name/description terms or metadata, do NOT map as Address
                if target == "Address" and (
                    any(ind in src_low for ind in NAME_INDICATOR_TERMS)
                    or any(ind in src_clean for ind in NAME_INDICATOR_TERMS)
                    or any(t in src_low for t in NON_ADDRESS_COLUMN_TERMS)
                    or any(t in src_clean for t in NON_ADDRESS_COLUMN_TERMS)
                ):
                    continue

                if any(p in src_low if len(p) > 2 else src_low == p for p in patterns) or any(
                    cp in src_clean if len(cp) > 2 else src_clean == cp for cp in clean_patterns
                ):
                    col_map[target] = src_col
                    used_src_cols.add(src_col)
                    break

        # Stage 4: recover fragmented/reversed headings only as a last resort.
        for target in detection_order:
            if target in col_map:
                continue
            if target in {"RegisterType", "Action", "Tag", "ScaleFactor"}:
                continue
            patterns = COLUMN_MAPPING.get(target, [target.lower()])
            best_source = None
            best_score = 0.0
            for src_col in all_keys:
                if src_col in used_src_cols:
                    continue
                if target == "Address":
                    src_low = str(src_col).lower().strip()
                    src_clean = RE_CLEAN_WHITESPACE.sub("", src_low)
                    if (
                        any(ind in src_low for ind in NAME_INDICATOR_TERMS)
                        or any(ind in src_clean for ind in NAME_INDICATOR_TERMS)
                        or any(t in src_low for t in NON_ADDRESS_COLUMN_TERMS)
                        or any(t in src_clean for t in NON_ADDRESS_COLUMN_TERMS)
                    ):
                        continue
                score = (fuzzy_score_fn or fuzzy_header_score)(str(src_col), patterns)
                if score > best_score:
                    best_source = src_col
                    best_score = score
            if best_source is not None and best_score >= 0.75:
                col_map[target] = best_source
                used_src_cols.add(best_source)

        if "Address" not in col_map:
            if "HighByte" in col_map and "LowByte" in col_map:
                col_map["Address"] = "__high_low_combined__"
            else:
                if diagnostics is not None:
                    for _ in itertools.chain(buffer, iterator):
                        line += 1
                        _report(line, "row_skipped", "Address", "No address column in table.")
                continue

        length_src = str(col_map.get("Length", "")).lower()
        length_is_register_quantity = any(
            p in length_src for p in ("quantity", "count", "qty", "reg")
        )

        current_section_reg_type = None
        last_valid_name = ""
        last_emitted_addr: str | None = None

        def process_row(
            r: dict[str, Any],
            line: int,
            col_map: dict[str, Any] = col_map,
            length_is_register_quantity: bool = length_is_register_quantity,
            length_src: str = length_src,
        ) -> dict[str, Any] | None:
            nonlocal current_section_reg_type, last_valid_name, last_emitted_addr

            new_row = {target: r.get(src_col) for target, src_col in col_map.items()}
            for field in _JSON_FIELDS.values():
                if field in r and field not in (mapping or {}) and field not in col_map:
                    new_row[field] = r[field]
            if col_map.get("Address") == "__high_low_combined__":
                raw_hi = str(r.get(col_map["HighByte"], "")).strip()
                raw_lo = str(r.get(col_map["LowByte"], "")).strip()
                if all(re.fullmatch(r"[a-fA-F0-9]{1,2}", part) for part in (raw_hi, raw_lo)):
                    addr_val = f"0x{raw_hi.zfill(2)}{raw_lo.zfill(2)}"
                else:
                    return None
            else:
                raw_address = new_row.get("Address")
                addr_val = str(raw_address).strip() if raw_address is not None else ""
            is_hex_h = bool(re.fullmatch(r"[0-9a-fA-F]+h", addr_val))
            if not addr_val or (
                not is_hex_h
                and addr_val.casefold().startswith(
                    ("function", "fonction", "code fonction", "fc", "modbus addr")
                )
            ):
                banner = " ".join(str(v) for v in r.values() if v is not None)
                current_section_reg_type = (
                    _section_register_type(banner) or current_section_reg_type
                )
                if not addr_val:
                    return None

            # Drop phantom wrapped rows where all other descriptive cells are empty
            other_non_empty = [
                str(v).strip()
                for k, v in r.items()
                if k != col_map.get("Address") and v is not None and str(v).strip()
            ]
            if not other_non_empty:
                return None

            # Filter sub-table header repeats (e.g. Address == 'addr'/'address' and Type == 'type')
            addr_low = addr_val.lower()
            raw_type_str = str(new_row.get("Type", "")).strip().lower()
            if addr_low in (
                "addr",
                "address",
                "address (dec)",
                "registre",
            ) and raw_type_str in ("type", "data type", "format", "datatype"):
                return None

            # Filter instruction / banner rows where Address contains long instruction text, Function Code notes, or Modbus Addr headers
            if (
                (
                    len(addr_val) > 15
                    and not RE_HEX_OR_DEC.match(RE_CLEAN_WHITESPACE.sub("", addr_val))
                )
                or "modbus addr" in addr_low
                or "function code" in addr_low
            ):
                return None

            # Collapse whitespace in addresses caused by fragmented font rendering in PDFs
            compact_addr = RE_CLEAN_WHITESPACE.sub("", addr_val)
            if "," in compact_addr:
                if not re.fullmatch(r"\d{1,3},\d{3}(?:_\d+){0,2}", compact_addr):
                    _report(line, "INVALID_ADDRESS", "Address", "Ambiguous comma in address")
                    raise ExtractionError(f"Ambiguous register address at row {line}")
                compact_addr = compact_addr.replace(",", "")
                addr_val = compact_addr
            clean_num = compact_addr

            if clean_num.endswith(".0"):
                clean_num = clean_num[:-2]
                compact_addr = compact_addr[:-2]
            if (clean_num.isascii() and clean_num.isdigit()) or (
                clean_num.lower().startswith("0x") and clean_num[2:].isalnum()
            ):
                addr_val = compact_addr

            # Filter out banner/text sentences mistakenly mapped to Address
            if (
                not (
                    (clean_num.isascii() and clean_num.isdigit())
                    or (
                        clean_num.lower().startswith("0x")
                        and all(c in "0123456789abcdefABCDEF" for c in clean_num[2:])
                    )
                    or (
                        clean_num.lower().endswith("h")
                        and all(c in "0123456789abcdefABCDEF" for c in clean_num[:-1])
                    )
                    or (
                        any(sep in clean_num for sep in ("_", "-", "~", "\u2013", "\u2014"))
                        and any(c.isascii() and c.isdigit() for c in clean_num)
                        and len(clean_num) < 25
                    )
                )
                or len(clean_num) > 25
            ):
                return None

            sbit = str(r.get(col_map.get("StartBit", ""), "")).strip()
            slen = str(r.get(col_map.get("Length", ""), "")).strip()
            compact_slen = RE_CLEAN_WHITESPACE.sub("", slen)
            if compact_slen.isascii() and compact_slen.isdigit():
                slen = compact_slen

            raw_type = new_row.get("Type", "U16")
            dtype = Generator.normalize_type(raw_type)
            new_row["Type"] = dtype
            addr = addr_val

            is_string_type = dtype == "STRING" or dtype.startswith("STR")
            is_byte_length_type = is_string_type or dtype == "RAW"
            if is_byte_length_type and slen.isdigit() and length_is_register_quantity:
                # Convert 16-bit word length into Webdyn byte length (1 register = 2 bytes)
                slen = str(int(slen) * 2)
            elif (
                dtype.startswith("STR")
                and dtype[3:].isdigit()
                and slen.isdigit()
                and int(slen) == int(dtype[3:]) // 2
            ):
                slen = dtype[3:]

            if dtype == "BITS" and "_" not in addr:
                if sbit != "":
                    if slen == "":
                        slen = "1"
                else:
                    sbit = "0"
                    if slen == "" or "bit" not in length_src:
                        slen = "16"
                addr = f"{addr}_{sbit}_{slen}"
            elif is_byte_length_type and "_" not in addr:
                if slen == "":
                    if dtype.startswith("STR") and dtype[3:].isdigit():
                        slen = dtype[3:]
                    else:
                        slen = "2"
                addr = f"{addr}_{slen}"

            new_row["Address"] = Generator.apply_address_offset(addr, address_offset)
            if address_offset:
                _report(
                    line,
                    "ADDRESS_OFFSET",
                    "Address",
                    f"{addr} shifted by {address_offset} to {new_row['Address']}",
                )

            (
                normalize_scaling_fn
                or (lambda r, line_no: normalize_scaling(r, line_no, report_fn=report_fn))
            )(new_row, line)

            var_name = str(new_row.get("Name") or "").strip()
            if var_name in ("“", '"', "”", "«", "»") and last_valid_name:
                var_name = last_valid_name
                new_row["Name"] = last_valid_name
            elif var_name and var_name not in (":", "--", "-"):
                last_valid_name = var_name

            # Filter spacer rows like "40614-40720 :"
            if var_name in (":", "--", "-") and any(
                sep in clean_num for sep in ("-", "\u2013", "\u2014", "~")
            ):
                return None

            # Drop phantom wrapped rows that duplicate the previous row address with empty name
            if not var_name and addr_val == last_emitted_addr:
                return None
            raw_tag = str(new_row.get("Tag") or "").strip()
            if raw_tag:
                if canonical_tags:
                    from DefFileGenerator.semantics.tags import normalize_tag_to_sunpm

                    norm_raw = normalize_tag_to_sunpm(raw_tag)
                    if norm_raw:
                        new_row["Tag"] = norm_raw
                        raw_tag = norm_raw
                assigned_tags.add(raw_tag)
            elif var_name:
                if canonical_tags:
                    from DefFileGenerator.knowledge_miner import infer_sunpm_tag
                    from DefFileGenerator.semantics.tags import normalize_tag_to_sunpm

                    inferred_tag = infer_sunpm_tag(variable_name=var_name)
                    if not inferred_tag:
                        inferred_tag = normalize_tag_to_sunpm(infer_webdyn_tag(var_name))
                    rw_check = (
                        str(new_row.get("Action") or new_row.get("ReadWrite") or "").strip().upper()
                    )
                    fc_raw_val = str(
                        new_row.get("RegisterType") or current_section_reg_type or ""
                    ).strip()
                    fc_code = _CODE_ALIASES.get(fc_raw_val.casefold())
                    if fc_code is None:
                        fc_low = fc_raw_val.lower()
                        if "input" in fc_low or "ir" == fc_low:
                            fc_code = "4"
                        elif "discrete" in fc_low or "di" == fc_low:
                            fc_code = "2"
                    is_ro = (
                        rw_check in {"R", "RO", "READ", "READ-ONLY", "READ ONLY", "4"}
                        or "read only" in rw_check.lower()
                        or "lecture seule" in rw_check.lower()
                        or fc_code in {"2", "4"}
                    )
                    if inferred_tag.startswith("CMD_") and is_ro:
                        inferred_tag = ""
                else:
                    inferred_tag = infer_webdyn_tag(var_name)
                if inferred_tag and inferred_tag not in assigned_tags:
                    new_row["Tag"] = inferred_tag
                    assigned_tags.add(inferred_tag)

            # Fallback to ReadWrite column or learned Action code
            if new_row.get("Action") in (None, ""):
                rw_str = str(new_row.get("ReadWrite") or "").strip()
                n_low = var_name.lower().strip()
                is_placeholder = (
                    n_low in {"res", "res.", "nc", "padding", "dummy"}
                    or bool(re.search(r"\breserved\b", n_low))
                    or bool(
                        re.fullmatch(r"(?:reserve|pad(?:ding)?|dummy)(?:[\s_#-]*[0-9]+)?", n_low)
                    )
                )
                if is_placeholder:
                    new_row["Action"] = "0"
                    _report(line, "reserved", "Action", "Reserved entry disabled.")
                elif rw_str:
                    new_row["Action"] = rw_str
                elif var_name:
                    fc_val = str(new_row.get("RegisterType") or "4").strip()
                    new_row["Action"] = infer_action_code(var_name, fc=fc_val, rw_field=rw_str)

            register_type = new_row.get("RegisterType")
            code_token = str(register_type).strip().casefold()
            if isinstance(register_type, float) and register_type.is_integer():
                code_token = str(int(register_type))
                register_type = code_token
                new_row["RegisterType"] = code_token
            if isinstance(register_type, bool) or (
                (
                    isinstance(register_type, (int, float))
                    or re.fullmatch(r"(?:0x[0-9a-f]+|(?:fc)?[0-9]+)", code_token)
                )
                and code_token not in _CODE_ALIASES
            ):
                _report(line, "INVALID_FC", "RegisterType", "Invalid function code")
                raise ExtractionError(f"Invalid function code at row {line}")
            if register_type is None or not code_token:
                new_row["RegisterType"] = current_section_reg_type or "Holding Register"
            elif code_token in _CODE_ALIASES and code_token == "0x0f":
                new_row["RegisterType"] = "Coil"

            last_emitted_addr = addr_val
            return new_row

        for row in itertools.chain(buffer, iterator):
            line += 1
            processed = process_row(row, line)
            if diagnostics is not None:
                if not processed:
                    _report(
                        line,
                        "row_skipped",
                        "Address",
                        "Invalid address, repeated header or empty record.",
                    )
                else:
                    for field, value in processed.items():
                        source = row.get(col_map.get(field, field))
                        if value is not None and str(source) != str(value):
                            _report(line, "normalized", field, f"{field} normalized or inferred.")
            if processed:
                yield processed
