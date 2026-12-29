"""Strict and lenient WebdynSunPM definition CSV validators."""

from __future__ import annotations

import codecs
import csv
import io
import logging
import math
import os
from collections.abc import Callable
from typing import IO, Any

from .models import (
    ALLOWED_ACTIONS,
    MAX_DOCUMENT_INPUT_BYTES,
    MODBUS_VALID_INFO1,
    ValidationIssue,
    ValidationReport,
)
from .sanitization import parse_numeric, valid_definition_header
from .types_and_addresses import (
    check_address_overlap,
    is_canonical_type,
    validate_address,
    validate_type,
)


def validate_row_info1(
    info1: Any,
    line_num: int,
    strict: bool,
    issues: list[ValidationIssue],
    type_counts: dict[str, int],
) -> tuple[str, bool]:
    """Validate the Info1 Modbus function code field."""
    info1_str = str(info1).strip()
    if info1_str not in MODBUS_VALID_INFO1:
        msg = f"Line {line_num}: Invalid Info1 '{info1}' (expected 1, 2, 3, or 4)."
        logging.warning(msg)
        issues.append(
            ValidationIssue(
                line=line_num,
                severity="ERROR" if strict else "WARNING",
                code="INVALID_INFO1",
                field="Info1",
                message=msg,
            )
        )
        return info1_str, not strict
    type_counts[info1_str] = type_counts.get(info1_str, 0) + 1
    return info1_str, True


def validate_row_tag(
    tag: Any,
    line_num: int,
    seen_tags: dict[str, int],
    issues: list[ValidationIssue],
) -> bool:
    """Validate variable Tag uniqueness."""
    tag_clean = str(tag).strip() if tag is not None else ""
    if tag_clean:
        if tag_clean in seen_tags:
            msg = f"Line {line_num}: Fatal Error - Duplicate Tag '{tag_clean}' (previously at line {seen_tags[tag_clean]})."
            logging.error(msg)
            issues.append(
                ValidationIssue(
                    line=line_num,
                    severity="ERROR",
                    code="DUPLICATE_TAG",
                    field="Tag",
                    message=msg,
                )
            )
            return False
        seen_tags[tag_clean] = line_num
    return True


def validate_row_type(
    info3: Any,
    line_num: int,
    issues: list[ValidationIssue],
    strict: bool = True,
) -> bool:
    """Validate the Webdyn SunPM data type."""
    info3_str = str(info3).strip() if info3 is not None else ""
    if not info3_str and not strict:
        msg = f"Line {line_num}: Empty Type defaulted to 'U16' in non-strict mode."
        logging.warning(msg)
        issues.append(
            ValidationIssue(
                line=line_num,
                severity="WARNING",
                code="EMPTY_TYPE",
                field="Info3",
                message=msg,
            )
        )
        return True
    type_valid = is_canonical_type(info3_str) if strict else validate_type(info3_str)
    if not type_valid:
        msg = f"Line {line_num}: Invalid Type '{info3}'."
        logging.warning(msg)
        issues.append(
            ValidationIssue(
                line=line_num,
                severity="ERROR",
                code="INVALID_TYPE",
                field="Info3",
                message=msg,
            )
        )
        return False
    return True


def validate_row_address(
    info2: Any,
    info3: Any,
    line_num: int,
    strict: bool,
    issues: list[ValidationIssue],
) -> bool:
    """Validate register address format and boundary range."""
    if not validate_address(info2, info3, strict=strict):
        msg = f"Line {line_num}: Invalid address or range '{info2}' for Type '{info3}'."
        logging.error(msg)
        issues.append(
            ValidationIssue(
                line=line_num,
                severity="ERROR",
                code="INVALID_ADDRESS",
                field="Info2",
                message=msg,
            )
        )
        return False
    return True


def validate_row_action(
    action_val: str,
    line_num: int,
    strict: bool,
    issues: list[ValidationIssue],
    *,
    tag: str = "",
    allowed_actions: frozenset[str] | list[str] = ALLOWED_ACTIONS,
) -> bool:
    """Validate the Action access permission code."""
    if ((strict or action_val) and action_val not in allowed_actions) or (
        tag.strip().startswith("CMD_") and action_val not in {"0", "1"}
    ):
        msg = f"Line {line_num}: Invalid Action '{action_val}'."
        logging.warning(msg)
        issues.append(
            ValidationIssue(
                line=line_num,
                severity="ERROR" if strict else "WARNING",
                code="INVALID_ACTION",
                field="Action",
                message=msg,
            )
        )
        return not strict
    return True


def validate_row_coefs(
    row: list[str],
    line_num: int,
    strict: bool,
    issues: list[ValidationIssue],
) -> bool:
    """Validate CoefA and CoefB finite float values."""
    valid = True
    for coef_idx, coef_name in ((7, "CoefA"), (8, "CoefB")):
        c_val = str(row[coef_idx]).strip()
        if not c_val and not strict:
            continue
        parsed_coef = parse_numeric(c_val, default=math.nan)
        if "," in c_val or "/" in c_val or not math.isfinite(parsed_coef):
            msg = f"Line {line_num}: Non-numeric {coef_name} '{c_val}'."
            logging.warning(msg)
            issues.append(
                ValidationIssue(
                    line=line_num,
                    severity="ERROR" if strict else "WARNING",
                    code="INVALID_COEF",
                    field=coef_name,
                    message=msg,
                )
            )
            if strict:
                valid = False
        elif coef_name == "CoefA" and parsed_coef == 0.0:
            msg = f"Line {line_num}: Zero CoefA '{c_val}' scales measurements to zero."
            logging.warning(msg)
            issues.append(
                ValidationIssue(
                    line=line_num,
                    severity="WARNING",
                    code="ZERO_COEF_A",
                    field=coef_name,
                    message=msg,
                )
            )
    return valid


def validate_csv_stream(
    stream: IO[str],
    *,
    strict: bool = False,
    strict_overlap: bool = False,
    check_overlap: bool = True,
    filename: str = "",
    allowed_actions: frozenset[str] | list[str] = ALLOWED_ACTIONS,
    overlap_fn: Callable[..., bool] | None = None,
) -> ValidationReport:
    """Core validation routine shared by file-based and in-memory CSV validators."""
    valid = True
    issues: list[ValidationIssue] = []
    seen_tags: dict[str, int] = {}
    address_usage: dict[str, dict[str, Any]] = {}
    warned_lines: set[tuple[int, int]] = set()
    type_counts: dict[str, int] = {}
    total_registers = 0
    check_overlap_cb = overlap_fn or check_address_overlap

    try:
        reader = csv.reader(stream, delimiter=";", strict=strict)
        header = next(reader, None)
        if (
            not header
            or len(header) < 2
            or not any(header)
            or (strict and not valid_definition_header(header))
        ):
            msg = "Invalid WebdynSunPM header."
            logging.error(msg)
            return ValidationReport(
                is_valid=False,
                register_count=0,
                issues=[
                    ValidationIssue(
                        line=1,
                        severity="ERROR",
                        code="INVALID_HEADER",
                        field="header",
                        message=msg,
                    )
                ],
                stats={"errors": 1, "warnings": 0, "types": {}, "registers": 0},
            )

        for line_num, row in enumerate(reader, start=2):
            if not row or not any(row):
                continue
            if len(row) != 11:
                column_issue = "INSUFFICIENT_COLUMNS" if len(row) < 11 else "EXCESS_COLUMNS"
                msg = f"Line {line_num}: Row must have exactly 11 columns ({len(row)}/11)."
                logging.warning(msg)
                issues.append(
                    ValidationIssue(
                        line=line_num,
                        severity="ERROR" if strict else "WARNING",
                        code=column_issue,
                        field="row",
                        message=msg,
                    )
                )
                if strict:
                    valid = False
                continue

            total_registers += 1
            if strict and row[0] != str(total_registers):
                valid = False
                issues.append(
                    ValidationIssue(
                        line_num,
                        "ERROR",
                        "INVALID_INDEX",
                        "Index",
                        f"Expected one-based index {total_registers}",
                    )
                )
            info1, info2, info3, name, tag = row[1], row[2], row[3], row[5], row[6]

            info1_str, is_info1_valid = validate_row_info1(
                info1, line_num, strict, issues, type_counts
            )
            if not is_info1_valid:
                valid = False

            if not validate_row_tag(tag, line_num, seen_tags, issues):
                valid = False

            if not validate_row_type(info3, line_num, issues, strict=strict):
                valid = False

            if not validate_row_address(info2, info3, line_num, strict, issues):
                valid = False

            action_val = str(row[10]).strip()
            if not validate_row_action(
                action_val, line_num, strict, issues, tag=tag, allowed_actions=allowed_actions
            ):
                valid = False

            if not validate_row_coefs(row, line_num, strict, issues):
                valid = False

            if check_overlap:
                prev_warned = len(warned_lines)
                check_overlap_cb(
                    info1_str,
                    info2,
                    info3,
                    name,
                    line_num,
                    address_usage,
                    warned_lines,
                    log_warnings=bool(strict_overlap),
                )
                if len(warned_lines) > prev_warned:
                    issues.append(
                        ValidationIssue(
                            line=line_num,
                            severity="ERROR" if strict_overlap else "WARNING",
                            code="ADDRESS_OVERLAP",
                            field="Info2",
                            message=f"Line {line_num}: Address overlap detected for '{name}' at {info2}.",
                        )
                    )

        if strict_overlap and warned_lines:
            msg = "Address overlaps detected. Validation failed."
            logging.error(msg)
            valid = False

        err_count = sum(1 for i in issues if i.severity == "ERROR")
        warn_count = sum(1 for i in issues if i.severity == "WARNING")
        return ValidationReport(
            is_valid=valid,
            register_count=total_registers,
            issues=issues,
            stats={
                "errors": err_count,
                "warnings": warn_count,
                "types": type_counts,
                "registers": total_registers,
            },
        )
    except (OSError, csv.Error, UnicodeError) as e:
        ctx = f" ({filename})" if filename else ""
        msg = f"Error reading definition file{ctx}: {e}"
        logging.error(msg)
        return ValidationReport(
            is_valid=False,
            register_count=0,
            issues=[
                ValidationIssue(
                    line=0,
                    severity="ERROR",
                    code="IO_ERROR",
                    field="file",
                    message=msg,
                )
            ],
            stats={"errors": 1, "warnings": 0, "types": {}, "registers": 0},
        )


def validate_csv_text_detailed(
    text: str,
    filename: str = "",
    strict: bool = False,
    strict_overlap: bool = False,
    *,
    check_overlap: bool = True,
    allowed_actions: frozenset[str] | list[str] = ALLOWED_ACTIONS,
    overlap_fn: Callable[..., bool] | None = None,
) -> ValidationReport:
    """Validate in-memory WebdynSunPM definition CSV text without disk I/O."""
    return validate_csv_stream(
        io.StringIO(text, newline=""),
        strict=strict,
        strict_overlap=strict_overlap,
        check_overlap=check_overlap,
        filename=filename,
        allowed_actions=allowed_actions,
        overlap_fn=overlap_fn,
    )


def _detect_csv_encoding(filepath: str, strict: bool) -> tuple[str | None, ValidationReport | None]:
    if os.path.getsize(filepath) > MAX_DOCUMENT_INPUT_BYTES:
        msg = f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes: {filepath}"
        logging.error(msg)
        return None, ValidationReport(
            is_valid=False,
            register_count=0,
            issues=[ValidationIssue(0, "ERROR", "IO_ERROR", "file", msg)],
            stats={"errors": 1, "warnings": 0, "types": {}, "registers": 0},
        )
    with open(filepath, "rb") as f:
        header_bytes = f.read(4)
        if header_bytes.startswith((b"\xff\xfe", b"\xfe\xff")):
            if strict:
                msg = f"UTF-16 BOM is prohibited in strict mode: {filepath}"
                logging.error(msg)
                return None, ValidationReport(
                    is_valid=False,
                    register_count=0,
                    issues=[ValidationIssue(0, "ERROR", "IO_ERROR", "encoding", msg)],
                    stats={"errors": 1, "warnings": 0, "types": {}, "registers": 0},
                )
            return "utf-16", None
        if header_bytes.startswith(b"\xef\xbb\xbf"):
            if strict:
                msg = f"UTF-8 BOM is prohibited in strict mode: {filepath}"
                logging.error(msg)
                return None, ValidationReport(
                    is_valid=False,
                    register_count=0,
                    issues=[ValidationIssue(0, "ERROR", "IO_ERROR", "encoding", msg)],
                    stats={"errors": 1, "warnings": 0, "types": {}, "registers": 0},
                )
            return "utf-8-sig", None
        if strict:
            return "utf-8", None
        decoder = codecs.getincrementaldecoder("utf-8")()
        try:
            decoder.decode(header_bytes, final=False)
            total_read = len(header_bytes)
            while total_read < MAX_DOCUMENT_INPUT_BYTES:
                chunk = f.read(min(65536, MAX_DOCUMENT_INPUT_BYTES - total_read))
                if not chunk:
                    break
                total_read += len(chunk)
                decoder.decode(chunk, final=False)
            decoder.decode(b"", final=True)
            return "utf-8", None
        except UnicodeDecodeError:
            return "windows-1252", None


def validate_csv_detailed(
    filepath: str,
    strict: bool = False,
    strict_overlap: bool | None = None,
    *,
    check_overlap: bool = True,
    allowed_actions: frozenset[str] | list[str] = ALLOWED_ACTIONS,
    overlap_fn: Callable[..., bool] | None = None,
    encoding: str | None = None,
) -> ValidationReport:
    """Validate an existing WebdynSunPM definition CSV file and return a detailed report."""
    if not os.path.exists(filepath):
        msg = f"File not found: {filepath}"
        logging.error(msg)
        return ValidationReport(
            is_valid=False,
            register_count=0,
            issues=[
                ValidationIssue(
                    line=0,
                    severity="ERROR",
                    code="FILE_NOT_FOUND",
                    field="filepath",
                    message=msg,
                )
            ],
            stats={"errors": 1, "warnings": 0, "types": {}, "registers": 0},
        )

    if strict_overlap is None:
        strict_overlap = strict

    try:
        if encoding is None:
            chosen_encoding, err_report = _detect_csv_encoding(filepath, strict)
            if err_report is not None or chosen_encoding is None:
                assert err_report is not None
                return err_report
        else:
            if os.path.getsize(filepath) > MAX_DOCUMENT_INPUT_BYTES:
                msg = (
                    f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes: "
                    f"{filepath}"
                )
                logging.error(msg)
                return ValidationReport(
                    is_valid=False,
                    register_count=0,
                    issues=[ValidationIssue(0, "ERROR", "IO_ERROR", "file", msg)],
                    stats={"errors": 1, "warnings": 0, "types": {}, "registers": 0},
                )
            chosen_encoding = encoding

        with open(filepath, encoding=chosen_encoding, newline="") as f:
            return validate_csv_stream(
                f,
                strict=strict,
                strict_overlap=strict_overlap,
                check_overlap=check_overlap,
                filename=filepath,
                allowed_actions=allowed_actions,
                overlap_fn=overlap_fn,
            )
    except (OSError, csv.Error, UnicodeError) as e:
        msg = f"Error reading definition file: {e}"
        logging.error(msg)
        return ValidationReport(
            is_valid=False,
            register_count=0,
            issues=[
                ValidationIssue(
                    line=0,
                    severity="ERROR",
                    code="IO_ERROR",
                    field="file",
                    message=msg,
                )
            ],
            stats={"errors": 1, "warnings": 0, "types": {}, "registers": 0},
        )
