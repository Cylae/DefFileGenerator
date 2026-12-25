#!/usr/bin/env python3
"""
WebdynSunPM Definition File Generator and Validator (Facade).

Delegates domain logic to `DefFileGenerator.core.*` while preserving full
backward compatibility for all callers, CLI scripts, and unit tests.
"""

from __future__ import annotations

import argparse
import csv as csv
import logging
import math
import os
import re
import sys
import tempfile
from collections.abc import Iterable, Iterator
from pathlib import Path
from typing import IO, Any

if not __package__:
    _repo_root = str(Path(__file__).resolve().parent.parent)
    if _repo_root not in sys.path:
        sys.path.insert(0, _repo_root)

from DefFileGenerator.core.csv_writer import (
    generate_template as _core_generate_template,
)
from DefFileGenerator.core.csv_writer import (
    run_generator as _core_run_generator,
)
from DefFileGenerator.core.csv_writer import (
    write_output_csv as _core_write_output_csv,
)
from DefFileGenerator.core.models import (
    _PLACEHOLDER_NAME,
    _READ_ACTIONS,
    _TRAILING_NON_DIGIT_RE,
    _WRITE_ACTIONS,
    ACTION_READ_ONLY,
    ACTION_WRITE_ONLY,
    ALLOWED_ACTIONS,
    MAX_MODBUS_ADDRESS,
    MIN_MODBUS_ADDRESS,
    MODBUS_COIL,
    MODBUS_DISCRETE,
    MODBUS_HOLDING,
    MODBUS_INPUT,
    RE_TYPE_STR_CONV,
    TYPE_SYNONYMS_COMPILED,
    CSVHeaderConfig,
    GeneratorConfig,
    RegisterEntry,
    ValidationIssue,
    ValidationReport,
    WebdynDefConfig,
    _normalize_address_cached,
    peek_generator,
)
from DefFileGenerator.core.protocol_intel import (
    VALID_ADDRESS_CONVENTIONS,
    VALID_BYTE_ORDERS,
    VALID_DEDUPLICATE_POLICIES,
    apply_byte_order,
    canonicalize_unit,
    extract_embedded_unit,
    parse_scaling_expression,
    register_sort_key,
    resolve_modicon_address_str,
)
from DefFileGenerator.core.sanitization import (
    calculate_coefficients as _core_calculate_coefficients,
)
from DefFileGenerator.core.sanitization import (
    normalize_protocol as _core_normalize_protocol,
)
from DefFileGenerator.core.sanitization import (
    parse_numeric as _core_parse_numeric,
)
from DefFileGenerator.core.sanitization import (
    sanitize_csv_field as _core_sanitize_csv_field,
)
from DefFileGenerator.core.sanitization import (
    sanitize_unit as _core_sanitize_unit,
)
from DefFileGenerator.core.sanitization import (
    valid_definition_header as _core_valid_definition_header,
)
from DefFileGenerator.core.types_and_addresses import (
    DEFAULT_REGISTER_TYPE_MAP,
)
from DefFileGenerator.core.types_and_addresses import (
    apply_address_offset as _core_apply_address_offset,
)
from DefFileGenerator.core.types_and_addresses import (
    bit_slice as _core_bit_slice,
)
from DefFileGenerator.core.types_and_addresses import (
    check_address_overlap as _core_check_address_overlap,
)
from DefFileGenerator.core.types_and_addresses import (
    determine_info1 as _core_determine_info1,
)
from DefFileGenerator.core.types_and_addresses import (
    get_register_count as _core_get_register_count,
)
from DefFileGenerator.core.types_and_addresses import (
    is_canonical_type as _core_is_canonical_type,
)
from DefFileGenerator.core.types_and_addresses import (
    normalize_address_val as _core_normalize_address_val,
)
from DefFileGenerator.core.types_and_addresses import (
    normalize_type as _core_normalize_type,
)
from DefFileGenerator.core.types_and_addresses import (
    process_name_and_tag as _core_process_name_and_tag,
)
from DefFileGenerator.core.types_and_addresses import (
    validate_address as _core_validate_address,
)
from DefFileGenerator.core.types_and_addresses import (
    validate_type as _core_validate_type,
)
from DefFileGenerator.core.validator import (
    validate_csv_detailed as _core_validate_csv_detailed,
)
from DefFileGenerator.core.validator import (
    validate_csv_stream as _core_validate_csv_stream,
)
from DefFileGenerator.core.validator import (
    validate_csv_text_detailed as _core_validate_csv_text_detailed,
)
from DefFileGenerator.core.validator import (
    validate_row_action as _core_validate_row_action,
)
from DefFileGenerator.core.validator import (
    validate_row_address as _core_validate_row_address,
)
from DefFileGenerator.core.validator import (
    validate_row_coefs as _core_validate_row_coefs,
)
from DefFileGenerator.core.validator import (
    validate_row_info1 as _core_validate_row_info1,
)
from DefFileGenerator.core.validator import (
    validate_row_tag as _core_validate_row_tag,
)
from DefFileGenerator.core.validator import (
    validate_row_type as _core_validate_row_type,
)
from DefFileGenerator.io_utils import (
    _atomic_replace,
    paths_refer_to_same_file,
    staged_text_output,
    version_ledger_path,
)


class Generator:
    """Core engine facade delegating to `DefFileGenerator.core.*`."""

    def __init__(
        self, strict: bool = False, *, diagnostics: list[dict[str, Any]] | None = None
    ) -> None:
        self.register_type_map: dict[str, str] = dict(DEFAULT_REGISTER_TYPE_MAP)
        self.allowed_actions: list[str] = sorted(ALLOWED_ACTIONS, key=int)
        self.strict = strict
        self.diagnostics = diagnostics

    def _record(self, line: int, code: str, field: str, message: str, **details: Any) -> None:
        if self.diagnostics is not None:
            self.diagnostics.append(
                {"line": line, "code": code, "field": field, "message": message, **details}
            )
        if self.strict and (code.startswith("INVALID_") or code == "UNKNOWN_REGISTER_TYPE"):
            raise ValueError(f"Line {line}: {message}")

    @staticmethod
    def sanitize_csv_field(val: Any) -> str:
        """Sanitize a CSV field value against formula injection and delimiter issues."""
        return _core_sanitize_csv_field(val)

    @staticmethod
    def sanitize_unit(value: Any) -> str:
        """Sanitize an engineering unit string."""
        return _core_sanitize_unit(value)

    @staticmethod
    def normalize_protocol(protocol_str: Any) -> str:
        """Normalize a protocol name into its canonical WebdynSunPM identifier."""
        return _core_normalize_protocol(protocol_str)

    @staticmethod
    def valid_definition_header(header: list[str]) -> bool:
        """Check whether a CSV header row conforms to the 11-column WebdynSunPM format."""
        return _core_valid_definition_header(header)

    @staticmethod
    def normalize_type(dtype: Any) -> str:
        """Normalize a Modbus data type into its canonical WebdynSunPM type code."""
        return _core_normalize_type(dtype)

    @staticmethod
    def is_canonical_type(dtype: str) -> bool:
        """Return True if dtype is already a canonical WebdynSunPM type code."""
        return _core_is_canonical_type(dtype)

    @staticmethod
    def validate_type(dtype: str) -> bool:
        """Validate whether dtype is a supported canonical WebdynSunPM data type."""
        return _core_validate_type(dtype)

    @staticmethod
    def normalize_address_val(addr_part: Any) -> str:
        """Normalize a raw Modbus register address token."""
        return _core_normalize_address_val(addr_part)

    @staticmethod
    def validate_address(address: Any, dtype: str, strict: bool = True) -> bool:
        """Validate a register address or bit-sliced address against its data type."""
        return _core_validate_address(address, dtype, strict=strict)

    @staticmethod
    def get_register_count(dtype: str, address: str) -> int:
        """Return the number of 16-bit Modbus registers occupied by dtype."""
        return _core_get_register_count(dtype, address)

    @staticmethod
    def _parse_numeric(val: Any, default: float = 0.0) -> float:
        return _core_parse_numeric(val, default=default)

    @staticmethod
    def apply_address_offset(
        address: Any,
        offset: int,
        line_num: int | None = None,
        name: str | None = None,
    ) -> str:
        """Apply an integer address offset to a decimal or bit-sliced register address."""
        return _core_apply_address_offset(address, offset, line_num=line_num, name=name)

    def _process_name_and_tag(
        self,
        name: str,
        tag: str,
        line_num: int,
        seen_names: dict[str, int],
        seen_tags: dict[str, int],
        next_suffix: dict[str, int] | None = None,
    ) -> str:
        return _core_process_name_and_tag(
            name,
            tag,
            line_num,
            seen_names,
            seen_tags,
            next_suffix,
            strict=self.strict,
            record_fn=self._record,
        )

    def _determine_info1(self, reg_type_str: str, line_num: int = 0) -> str:
        return _core_determine_info1(
            reg_type_str,
            line_num=line_num,
            register_type_map=self.register_type_map,
            record_fn=self._record,
        )

    @staticmethod
    def _bit_slice(address: str, dtype: str) -> tuple[int, int] | None:
        return _core_bit_slice(address, dtype)

    def _check_address_overlap(
        self,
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
        return _core_check_address_overlap(
            info1,
            address,
            dtype,
            name,
            line_num,
            address_usage,
            warned_lines,
            log_warnings=log_warnings,
            record_on_overlap=record_on_overlap,
        )

    @staticmethod
    def _calculate_coefficients(
        factor_str: Any, offset_str: Any, scale_factor_str: Any, *, reject_invalid: bool = False
    ) -> tuple[str, str]:
        return _core_calculate_coefficients(
            factor_str, offset_str, scale_factor_str, reject_invalid=reject_invalid
        )

    def process_rows(
        self,
        rows: Iterable[dict[str, Any]],
        address_offset: int = 0,
        *,
        address_convention: str = "none",
        byte_order: str | None = None,
        sort_registers: bool = False,
        deduplicate_policy: str = "warn",
        canonicalize_units: bool = False,
        extract_units_from_name: bool = False,
    ) -> Iterator[dict[str, Any]]:
        """Stream and normalize raw register records into validated WebdynSunPM rows."""
        if address_convention not in VALID_ADDRESS_CONVENTIONS:
            raise ValueError(f"Unknown address convention: {address_convention!r}")
        if (
            byte_order is not None
            and byte_order.strip()
            and byte_order.strip().upper() not in VALID_BYTE_ORDERS
        ):
            raise ValueError(f"Unknown byte order: {byte_order!r}")
        if deduplicate_policy not in VALID_DEDUPLICATE_POLICIES:
            raise ValueError(f"Unknown deduplicate policy: {deduplicate_policy!r}")

        seen_names: dict[str, int] = {}
        seen_tags: dict[str, int] = {}
        next_suffix: dict[str, int] = {}
        address_usage: dict[str, dict[str, Any]] = {}
        warned_lines: set[tuple[int, int]] = set()
        collected: list[dict[str, Any]] | None = [] if sort_registers else None

        for line_num, row in enumerate(rows, start=2):
            if not any(v is not None and v != "" for v in row.values()):
                self._record(line_num, "EMPTY_ROW", "row", "Skipped empty row")
                continue
            norm_row = {
                (k.lower().strip() if k is not None else ""): (
                    str(v).strip() if v is not None else ""
                )
                for k, v in row.items()
            }
            info4 = ""
            if (
                "address" not in norm_row
                and {
                    "info1",
                    "info2",
                    "info3",
                    "info4",
                    "name",
                    "tag",
                    "coefa",
                    "coefb",
                    "unit",
                    "action",
                }
                <= norm_row.keys()
            ):
                info4 = norm_row["info4"]
                norm_row.update(
                    registertype=norm_row["info1"],
                    address=norm_row["info2"],
                    type=norm_row["info3"],
                    factor=norm_row["coefa"],
                    offset=norm_row["coefb"],
                )
            name = str(norm_row.get("name") or "").strip()
            tag = str(norm_row.get("tag") or "").strip()
            reg_type_str = str(
                norm_row.get("registertype")
                or norm_row.get("function")
                or norm_row.get("functioncode")
                or norm_row.get("fc")
                or ""
            ).strip()
            address = str(norm_row.get("address") or "").strip()
            dtype_raw = str(norm_row.get("type") or "").strip()
            factor = str(norm_row.get("factor") or "").strip()
            offset = str(norm_row.get("offset") or "").strip()
            unit = str(norm_row.get("unit") or "").strip()
            if re.sub(r"\s+", "", unit.casefold()) in {
                "-",
                "--",
                "\u2014",
                "\u2013",
                "n/a",
                "na",
                "none",
                "null",
            }:
                unit = ""
            action = str(norm_row.get("action") or "").strip()
            scale_factor_str = str(norm_row.get("scalefactor") or "").strip()

            if not name and not address:
                self._record(line_num, "MISSING_IDENTITY", "row", "Missing Name and Address")
                logging.warning(f"Line {line_num}: Skipping row with missing Name and Address.")
                continue

            if (
                _PLACEHOLDER_NAME.fullmatch(name) and action != "0"
            ) or dtype_raw.casefold() == "pad":
                self._record(line_num, "RESERVED", "Name", "Skipped reserved or padding entry")
                logging.info("Line %s: Skipping reserved or padding entry", line_num)
                continue

            if not name:
                name = f"Register_{address}"

            if extract_units_from_name and not unit and name:
                cleaned_name, extracted_unit = extract_embedded_unit(name)
                if extracted_unit:
                    name = cleaned_name
                    unit = extracted_unit
            if canonicalize_units and unit:
                unit = canonicalize_unit(unit)

            dtype = self.normalize_type(dtype_raw)
            if not self.validate_type(dtype):
                self._record(
                    line_num, "INVALID_TYPE", "Type", f"Skipped invalid type {dtype_raw!r}"
                )
                logging.warning(
                    f"Line {line_num}: Invalid Type '{dtype_raw}' (normalized to '{dtype}'). Skipping."
                )
                continue

            match_str = RE_TYPE_STR_CONV.match(dtype)
            if match_str:
                if "_" in address and address.partition("_")[2] != match_str.group(1):
                    self._record(
                        line_num, "INVALID_ADDRESS", "Address", "Conflicting string lengths"
                    )
                    continue
                dtype = "STRING"
                if "_" not in address:
                    address = f"{address}_{match_str.group(1)}"
            elif dtype == "BITS" and "_" not in address:
                address = f"{address}_0_16"

            if byte_order:
                dtype = apply_byte_order(dtype, byte_order, override=False)

            if address_convention != "none":
                resolved_addr, inferred_fc = resolve_modicon_address_str(
                    address, address_convention
                )
                if resolved_addr != address:
                    self._record(
                        line_num,
                        "MODICON_RESOLVED",
                        "Address",
                        f"Resolved {address_convention} address {address} -> {resolved_addr}",
                    )
                    address = resolved_addr
                if inferred_fc and not reg_type_str:
                    reg_type_str = inferred_fc

            original = address
            address = self.apply_address_offset(address, address_offset, line_num, name)
            if address_offset:
                self._record(
                    line_num,
                    "ADDRESS_OFFSET",
                    "Address",
                    "Applied address offset",
                    source=original,
                    offset=address_offset,
                    address=address,
                )
            if dtype in {"STRING", "STRING_W", "STRING_B", "STRING_WB"} and "_" in address:
                address = _TRAILING_NON_DIGIT_RE.sub("", address)

            if not self.validate_address(address, dtype):
                self._record(
                    line_num, "INVALID_ADDRESS", "Address", f"Skipped invalid address {address!r}"
                )
                logging.warning(
                    f"Line {line_num}: Invalid Address '{address}' for Type '{dtype}'. Skipping."
                )
                continue

            if factor and not math.isfinite(self._parse_numeric(factor, default=math.nan)):
                parsed_expr = parse_scaling_expression(factor)
                if parsed_expr is not None:
                    expr_gain, expr_offset = parsed_expr
                    factor = str(expr_gain)
                    if expr_offset != 0.0:
                        if not offset:
                            offset = str(expr_offset)
                        else:
                            base_offset = self._parse_numeric(offset, default=math.nan)
                            if math.isfinite(base_offset):
                                offset = str(base_offset + expr_offset)
                    self._record(
                        line_num,
                        "SCALING_EXPR_PARSED",
                        "Factor",
                        f"Parsed scaling expression into factor={factor}, offset={offset or '0'}",
                    )

            try:
                coef_a, coef_b = self._calculate_coefficients(
                    factor, offset, scale_factor_str, reject_invalid=True
                )
            except ValueError as exc:
                self._record(line_num, "INVALID_SCALING", "Factor", str(exc))
                logging.warning("Line %s: Skipping row: %s", line_num, exc)
                continue

            act_str = action.upper()
            if (
                act_str
                and act_str not in _READ_ACTIONS
                and act_str not in _WRITE_ACTIONS
                and act_str not in self.allowed_actions
            ) or (tag.startswith("CMD_") and act_str != "0" and act_str not in _WRITE_ACTIONS):
                self._record(line_num, "INVALID_ACTION", "Action", "Invalid register access")
                logging.warning("Line %s: Skipping invalid register access", line_num)
                continue

            info1 = self._determine_info1(reg_type_str, line_num)
            if self._check_address_overlap(
                info1,
                address,
                dtype,
                name,
                line_num,
                address_usage,
                warned_lines,
                record_on_overlap=(deduplicate_policy == "warn"),
            ):
                self._record(
                    line_num,
                    "ADDRESS_OVERLAP",
                    "Address",
                    f"Address {address} overlaps an earlier entry in FC{info1}",
                )
                if deduplicate_policy == "drop":
                    self._record(
                        line_num,
                        "DROPPED_OVERLAP",
                        "Address",
                        f"Dropped overlapping register {name} at {address} in FC{info1}",
                    )
                    continue
                if deduplicate_policy == "strict":
                    raise ValueError(
                        f"Line {line_num}: Duplicate or overlapping address {address} in FC{info1} ({name})"
                    )

            tag = self._process_name_and_tag(
                name, tag, line_num, seen_names, seen_tags, next_suffix
            )

            if action == "0":
                norm_action = "0"
            elif tag.startswith("ALARM_") or tag in ("FAULT_CODE", "ALARM"):
                norm_action = "9"
            elif not act_str:
                norm_action = (
                    ACTION_READ_ONLY
                    if info1 in (MODBUS_DISCRETE, MODBUS_INPUT)
                    else ACTION_WRITE_ONLY
                )
            elif act_str in _READ_ACTIONS:
                if act_str != "4" and any(
                    k in name.lower()
                    for k in (
                        "alarm",
                        "alarme",
                        "status",
                        "fault",
                        "failure",
                        "fail",
                        "error",
                        "erreur",
                        "alert",
                        "alerte",
                        "trip",
                        "warning",
                        "d\u00e9faut",
                        "defaut",
                    )
                ):
                    norm_action = "9"
                else:
                    norm_action = ACTION_READ_ONLY
            elif act_str in _WRITE_ACTIONS:
                norm_action = ACTION_WRITE_ONLY
            else:
                norm_action = act_str

            processed = {
                "Info1": info1,
                "Info2": address,
                "Info3": dtype.upper(),
                "Info4": info4,
                "Name": name,
                "Tag": tag,
                "CoefA": coef_a,
                "CoefB": coef_b,
                "Unit": unit,
                "Action": norm_action,
            }
            if self.diagnostics is not None:
                self._record(
                    line_num,
                    "NORMALIZED",
                    "row",
                    "Normalized SunPM register",
                    output={
                        key: self.sanitize_csv_field(value) for key, value in processed.items()
                    },
                )
            if collected is not None:
                collected.append(processed)
            else:
                yield processed

        if collected is not None:
            collected.sort(key=register_sort_key)
            yield from collected

    def _validate_row_info1(
        self,
        info1: Any,
        line_num: int,
        strict: bool,
        issues: list[ValidationIssue],
        type_counts: dict[str, int],
    ) -> tuple[str, bool]:
        return _core_validate_row_info1(info1, line_num, strict, issues, type_counts)

    def _validate_row_tag(
        self,
        tag: Any,
        line_num: int,
        seen_tags: dict[str, int],
        issues: list[ValidationIssue],
    ) -> bool:
        return _core_validate_row_tag(tag, line_num, seen_tags, issues)

    def _validate_row_type(
        self,
        info3: Any,
        line_num: int,
        issues: list[ValidationIssue],
        strict: bool = True,
    ) -> bool:
        return _core_validate_row_type(info3, line_num, issues, strict=strict)

    def _validate_row_address(
        self,
        info2: Any,
        info3: Any,
        line_num: int,
        strict: bool,
        issues: list[ValidationIssue],
    ) -> bool:
        return _core_validate_row_address(info2, info3, line_num, strict, issues)

    def _validate_row_action(
        self,
        action_val: str,
        line_num: int,
        strict: bool,
        issues: list[ValidationIssue],
        *,
        tag: str = "",
    ) -> bool:
        return _core_validate_row_action(
            action_val, line_num, strict, issues, tag=tag, allowed_actions=self.allowed_actions
        )

    def _validate_row_coefs(
        self,
        row: list[str],
        line_num: int,
        strict: bool,
        issues: list[ValidationIssue],
    ) -> bool:
        return _core_validate_row_coefs(row, line_num, strict, issues)

    def _validate_csv_stream(
        self,
        stream: IO[str],
        *,
        strict: bool = False,
        strict_overlap: bool = False,
        check_overlap: bool = True,
        filename: str = "",
    ) -> ValidationReport:
        return _core_validate_csv_stream(
            stream,
            strict=strict,
            strict_overlap=strict_overlap,
            check_overlap=check_overlap,
            filename=filename,
            allowed_actions=self.allowed_actions,
            overlap_fn=self._check_address_overlap,
        )

    def validate_csv_text_detailed(
        self,
        text: str,
        filename: str = "",
        strict: bool = False,
        strict_overlap: bool = False,
        *,
        check_overlap: bool = True,
    ) -> ValidationReport:
        """Validate WebdynSunPM CSV text content and return a structured ValidationReport."""
        return _core_validate_csv_text_detailed(
            text,
            filename=filename,
            strict=strict,
            strict_overlap=strict_overlap,
            check_overlap=check_overlap,
            allowed_actions=self.allowed_actions,
            overlap_fn=self._check_address_overlap,
        )

    def validate_csv_detailed(
        self,
        filepath: str,
        strict: bool = False,
        strict_overlap: bool | None = None,
        *,
        check_overlap: bool = True,
        encoding: str | None = None,
    ) -> ValidationReport:
        """Validate a WebdynSunPM CSV file on disk and return a structured ValidationReport."""
        return _core_validate_csv_detailed(
            filepath,
            strict=strict,
            strict_overlap=strict_overlap,
            check_overlap=check_overlap,
            allowed_actions=self.allowed_actions,
            overlap_fn=self._check_address_overlap,
            encoding=encoding,
        )

    def validate_csv(
        self,
        filepath: str,
        strict: bool = False,
        strict_overlap: bool | None = None,
        *,
        encoding: str | None = None,
    ) -> bool:
        """Validate a WebdynSunPM CSV file and return True if it passes all checks."""
        if encoding is None:
            report = self.validate_csv_detailed(
                filepath, strict=strict, strict_overlap=strict_overlap
            )
        else:
            report = self.validate_csv_detailed(
                filepath, strict=strict, strict_overlap=strict_overlap, encoding=encoding
            )
        return report.is_valid

    @staticmethod
    def write_output_csv(
        output: str | os.PathLike[str] | Any | None,
        processed_rows: Iterable[dict[str, Any]],
        config: CSVHeaderConfig | GeneratorConfig | str | None = None,
        *args: Any,
        validation_strict: bool | None = None,
        **kwargs: Any,
    ) -> bool:
        """Write processed register rows to an atomic WebdynSunPM 11-column semicolon CSV."""
        raw_enc = (
            getattr(config, "encoding", None)
            if isinstance(config, (CSVHeaderConfig, GeneratorConfig))
            else kwargs.get("encoding")
        )
        enc_str = str(raw_enc).strip() if raw_enc else "utf-8"

        def _validate_cb(path: str, strict: bool) -> bool:
            if enc_str.lower().replace("_", "-") in {"utf-8", "utf8"}:
                return Generator().validate_csv(path, strict=strict)
            return Generator().validate_csv(path, strict=strict, encoding=enc_str)

        return _core_write_output_csv(
            output,
            processed_rows,
            config,
            *args,
            validation_strict=validation_strict,
            atomic_replace_fn=_atomic_replace,
            validate_fn=_validate_cb,
            tempfile_mod=tempfile,
            **kwargs,
        )


def generate_template(output_file: str | None, mode: str = "input") -> bool:
    return _core_generate_template(output_file, mode=mode, staged_text_output_fn=staged_text_output)


def run_generator(
    config: GeneratorConfig,
    input_data: Iterable[dict[str, Any]] | None = None,
) -> bool:
    return _core_run_generator(
        config,
        input_data,
        generator_cls=Generator,
        generate_template_fn=generate_template,
        version_ledger_path_fn=version_ledger_path,
        paths_refer_to_same_file_fn=paths_refer_to_same_file,
    )


def main() -> None:
    """Command-line entrypoint for the standalone def_gen script."""
    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s", force=True)
    parser = argparse.ArgumentParser(description="Generate WebdynSunPM Modbus definition file.")
    parser.add_argument("input_file", nargs="?", help="Input simplified CSV.")
    parser.add_argument("-o", "--output", help="Output CSV.")
    parser.add_argument("--manufacturer", help="Manufacturer name.")
    parser.add_argument("--model", help="Model name.")
    parser.add_argument("--protocol", default="Modbus")
    parser.add_argument("--category", default="Inverter")
    parser.add_argument("--forced-write", default="")
    parser.add_argument("--template", action="store_true")
    parser.add_argument("--template-mode", choices=["input", "definition"], default="input")
    parser.add_argument("--address-offset", type=int, default=0)
    args = parser.parse_args()
    config = GeneratorConfig(
        input_file=args.input_file,
        output=args.output,
        manufacturer=args.manufacturer,
        model=args.model,
        protocol=args.protocol,
        category=args.category,
        forced_write=args.forced_write,
        template=args.template,
        template_mode=args.template_mode,
        address_offset=args.address_offset,
    )
    if run_generator(config) is False:
        sys.exit(1)


__all__ = [
    "ACTION_READ_ONLY",
    "ACTION_WRITE_ONLY",
    "ALLOWED_ACTIONS",
    "CSVHeaderConfig",
    "Generator",
    "GeneratorConfig",
    "MAX_MODBUS_ADDRESS",
    "MIN_MODBUS_ADDRESS",
    "MODBUS_COIL",
    "MODBUS_DISCRETE",
    "MODBUS_HOLDING",
    "MODBUS_INPUT",
    "RegisterEntry",
    "TYPE_SYNONYMS_COMPILED",
    "ValidationIssue",
    "ValidationReport",
    "WebdynDefConfig",
    "_PLACEHOLDER_NAME",
    "_normalize_address_cached",
    "generate_template",
    "main",
    "peek_generator",
    "run_generator",
]


if __name__ == "__main__":
    main()
