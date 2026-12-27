"""
Production Suite Governor and Continuous Ingestion Engine.
Guarantees that any definition file added to `production/` strictly satisfies:
  1. Readable naming convention (<PREFIX>_<Manufacturer>_<Model>.csv)
  2. Modbus addressing within bounds (0..65535 or string addr_len)
  3. Action codes (0..12)
  4. Function codes (1, 2, 3, 4)
  5. Canonical SunPM tags without fatal duplicates
  6. Strict UTF-8 without BOM and 11-column semicolon CSV schema
"""

from __future__ import annotations

import csv
import io
import math
import os
import re
import threading
from collections import OrderedDict
from pathlib import Path
from typing import Any

from DefFileGenerator.core.models import ALLOWED_ACTIONS, MAX_DOCUMENT_INPUT_BYTES
from DefFileGenerator.core.sanitization import parse_numeric, valid_definition_header
from DefFileGenerator.def_gen import Generator

_DEFAULT_GENERATOR = Generator()
_ORIG_IS_CANONICAL_TYPE = Generator.is_canonical_type
_ORIG_VALIDATE_ADDRESS = Generator.validate_address
_ORIG_VALIDATE_CSV_TEXT_DETAILED = Generator.validate_csv_text_detailed
_DEFAULT_ALLOWED_ACTIONS_LIST = sorted(ALLOWED_ACTIONS, key=int)

VALID_PREFIXES = {"INV", "MET", "SEN", "BAT", "COM", "OTH"}
VALID_ACTIONS = set(ALLOWED_ACTIONS)
VALID_FUNCTION_CODES = {"1", "2", "3", "4"}
_UNIQUE_PHYSICAL_TAGS = frozenset(
    {
        "P_AC",
        "Q_AC",
        "S_AC",
        "P_DC",
        "FREQ",
        "PF",
        "E_TOT",
        "E_DAY",
        "MODEL",
        "SERIAL",
    }
)
_SIMPLE_ADDR_WIDTH: dict[str, int] = {
    "U16": 1,
    "I16": 1,
    "U8": 1,
    "I8": 1,
    "U32": 2,
    "I32": 2,
    "F32": 2,
    "IP": 2,
    "MAC": 3,
    "U64": 4,
    "I64": 4,
    "F64": 4,
    "IPV6": 8,
}
_FAST_VALID_COEFS: frozenset[str] = frozenset(
    {
        "1.000000",
        "0.000000",
        "0.100000",
        "0.010000",
        "0.001000",
        "0.000100",
        "10.000000",
        "100.000000",
        "1000.000000",
        "1",
        "0",
        "1.0",
        "0.0",
        "0.1",
        "0.01",
        "0.001",
        "10",
        "100",
        "1000",
        "-1",
        "-1.0",
        "-1.000000",
    }
)
_EXOTIC_LINE_BREAKS = "\x0b\x0c\x1c\x1d\x1e\x85\u2028\u2029"

NAMING_PATTERN = re.compile(
    r"^(INV|MET|SEN|BAT|COM|OTH)_([A-Za-z0-9\-]+)_([A-Za-z0-9\.\-_]+)\.csv$"
)

_PILLARS_CACHE_MAX = 4096
_PILLARS_CACHE_LOCK = threading.Lock()
_PILLARS_CACHE: OrderedDict[
    tuple[str, int, int, int, int, bool, bool], tuple[bool, tuple[str, ...]]
] = OrderedDict()


def clear_pillars_cache() -> None:
    """Clear the stat-keyed 5-pillar verification cache."""
    with _PILLARS_CACHE_LOCK:
        _PILLARS_CACHE.clear()


def _is_fast_default_generator(gen: Generator) -> bool:
    return (
        type(gen) is Generator
        and gen.allowed_actions == _DEFAULT_ALLOWED_ACTIONS_LIST
        and Generator.is_canonical_type is _ORIG_IS_CANONICAL_TYPE
        and Generator.validate_address is _ORIG_VALIDATE_ADDRESS
        and Generator.validate_csv_text_detailed is _ORIG_VALIDATE_CSV_TEXT_DETAILED
    )


def _is_valid_coef_fast(raw_coef: str) -> bool:
    c_val = raw_coef.strip()
    if c_val in _FAST_VALID_COEFS:
        return True
    if not c_val or "," in c_val or "/" in c_val:
        return False
    if c_val.isascii() and "_" not in c_val:
        try:
            val = float(c_val)
        except ValueError:
            return False
        if not math.isfinite(val):
            return False
        if val == 0.0:
            mantissa = c_val.lower().partition("e")[0]
            if any("1" <= ch <= "9" for ch in mantissa):
                return False
        return True
    return math.isfinite(parse_numeric(c_val, default=math.nan))


def _fast_parse_csv_rows(text: str, *, strict_crlf_clean: bool) -> list[list[str]] | None:
    """Split semicolon CSV text directly when no quotes or non-standard line breaks appear."""
    if '"' in text or "\x00" in text:
        return None
    if strict_crlf_clean:
        if any(ch in text for ch in _EXOTIC_LINE_BREAKS):
            return None
        lines = text.split("\r\n")
        if text.endswith("\r\n"):
            lines.pop()
        return [line.split(";") if line else [] for line in lines]
    if "\r" not in text and not any(ch in text for ch in _EXOTIC_LINE_BREAKS):
        lines = text.split("\n")
        if text.endswith("\n"):
            lines.pop()
        return [line.split(";") if line else [] for line in lines]
    return None


def _verify_file_pillars_core(
    file_path: Path,
    strict_crlf: bool = False,
    *,
    check_filename: bool = True,
    generator: Generator | None = None,
    return_data_rows: bool = False,
) -> tuple[bool, list[str], list[list[str]] | None]:
    """Single-pass 5-pillar validator optionally returning parsed non-empty data rows."""
    issues: list[str] = []
    filename = file_path.name

    # 1. Naming Check
    if check_filename:
        m = NAMING_PATTERN.match(filename)
        if not m:
            issues.append(
                f"Filename '{filename}' does not follow readable pattern <PREFIX>_<Manufacturer>_<Model>.csv"
            )
        else:
            pfx, _mfg, model = m.group(1), m.group(2), m.group(3)
            if pfx not in VALID_PREFIXES:
                issues.append(f"Invalid prefix '{pfx}' in filename '{filename}'")
            if model.endswith("_") or model.startswith("_"):
                issues.append(f"Dangling underscore in model '{model}' in filename '{filename}'")
            if "__" in filename:
                issues.append(f"Double underscore in filename '{filename}'")
            low_name = filename.lower()
            for bad_suffix in (
                "_2.csv",
                "_test.csv",
                "_draft.csv",
                "_wip.csv",
                "_old.csv",
                "_copy.csv",
            ):
                if low_name.endswith(bad_suffix):
                    issues.append(
                        f"Forbidden artifact suffix '{bad_suffix}' in filename '{filename}'"
                    )

    gen = generator if generator is not None else _DEFAULT_GENERATOR
    use_fast_unified = _is_fast_default_generator(gen)

    # Check stat-keyed cache when data rows aren't needed and default generator is unpatched
    cache_key: tuple[str, int, int, int, int, bool, bool] | None = None
    try:
        st = file_path.stat()
        file_size = st.st_size
        if file_size > MAX_DOCUMENT_INPUT_BYTES:
            issues.append(
                f"File '{filename}' exceeds maximum allowed size ({MAX_DOCUMENT_INPUT_BYTES} bytes)"
            )
            return False, issues, None
        if use_fast_unified and not return_data_rows:
            abs_str = os.path.normcase(os.path.abspath(os.fspath(file_path)))
            cache_key = (
                abs_str,
                st.st_dev,
                st.st_ino,
                st.st_mtime_ns,
                file_size,
                strict_crlf,
                check_filename,
            )
            with _PILLARS_CACHE_LOCK:
                cached = _PILLARS_CACHE.get(cache_key)
                if cached is not None:
                    _PILLARS_CACHE.move_to_end(cache_key)
                    return cached[0], list(cached[1]), None
    except OSError as e:
        issues.append(f"Cannot read file '{filename}': {e}")
        return False, issues, None

    # 2. BOM, Encoding & Line Endings Check
    text: str | None = None
    crlf_clean = False
    try:
        file_bytes = file_path.read_bytes()
        if file_bytes.startswith(b"\xef\xbb\xbf"):
            issues.append(f"File '{filename}' contains prohibited UTF-8 BOM")
        try:
            text = file_bytes.decode("utf-8")
        except UnicodeDecodeError as e:
            issues.append(f"File '{filename}' is not valid UTF-8: {e}")

        if strict_crlf:
            has_corrupt_cr = b"\r\r\n" in file_bytes
            if has_corrupt_cr:
                issues.append(f"File '{filename}' contains corrupted double CR (\\r\\r\\n)")
            remaining = file_bytes.replace(b"\r\n", b"")
            has_bare_eol = b"\r" in remaining or b"\n" in remaining
            if has_bare_eol:
                issues.append(f"File '{filename}': bare CR or LF without CRLF (must use CRLF)")
            crlf_clean = not has_corrupt_cr and not has_bare_eol
    except OSError as e:
        issues.append(f"Cannot read file '{filename}': {e}")
        return False, issues, None

    if text is None:
        return False, issues, None

    # 3. Single-pass CSV Parsing & Row-Level Checks
    data_rows_out: list[list[str]] | None = None
    try:
        rows_all = _fast_parse_csv_rows(text, strict_crlf_clean=crlf_clean)
        if rows_all is None:
            reader = csv.reader(io.StringIO(text, newline=""), delimiter=";", strict=True)
            rows_all = list(reader)

        if not rows_all:
            issues.append(f"File '{filename}' is empty")
            return False, issues, None

        header = rows_all[0]
        if len(header) != 11:
            issues.append(f"Header in '{filename}' has {len(header)} columns instead of 11")
        elif any(c.strip() for c in header[5:]):
            issues.append(f"Header in '{filename}' has non-empty reserved columns (columns 6-11)")
        proto_val = header[0].strip()
        if proto_val.lower() in ("modbusrtu", "modbustcp", "modbus_rtu", "modbus_tcp"):
            issues.append(
                f"Header protocol '{proto_val}' in '{filename}' is deprecated; must be 'Modbus'"
            )
        elif proto_val != "Modbus":
            issues.append(f"Header protocol '{proto_val}' in '{filename}' is not 'Modbus'")

        rows = rows_all[1:]
        if not rows:
            issues.append(f"File '{filename}' has no register rows")
            return False, issues, None

        seen_single_tags: set[str] = set()
        seen_tags_strict: dict[str, int] = {}
        extra_strict_errors: list[str] = []
        valid_header_strict = bool(header and len(header) >= 2 and any(header)) and (
            valid_definition_header(header)
        )
        if use_fast_unified and not valid_header_strict:
            extra_strict_errors.append("Webdyn validation error L1: Invalid WebdynSunPM header.")

        strict_reg_idx = 0
        type_cache: dict[str, bool] = {}
        if return_data_rows:
            data_rows_out = []

        for idx, row in enumerate(rows, 1):
            if len(row) != 11:
                issues.append(f"Line {idx} in '{filename}': expected 11 columns, got {len(row)}")
                if use_fast_unified and row and any(row):
                    line_num = idx + 1
                    extra_strict_errors.append(
                        f"Webdyn validation error L{line_num}: Line {line_num}: "
                        f"Row must have exactly 11 columns ({len(row)}/11)."
                    )
                continue

            if return_data_rows and data_rows_out is not None and any(c.strip() for c in row):
                data_rows_out.append(row)

            # Index
            if row[0] != str(idx):
                issues.append(f"Line {idx} in '{filename}': index mismatch '{row[0]}' != {idx}")

            # Function Code
            fc = row[1].strip()
            if fc not in VALID_FUNCTION_CODES:
                issues.append(f"Line {idx} in '{filename}': invalid Modbus function code '{fc}'")

            # Data Type
            dtype = row[3].strip()
            dtype_u = dtype.upper()
            width = _SIMPLE_ADDR_WIDTH.get(dtype_u)
            if width is not None:
                dtype_ok = True
            else:
                cached_t = type_cache.get(dtype)
                if cached_t is None:
                    cached_t = Generator.is_canonical_type(dtype)
                    type_cache[dtype] = cached_t
                dtype_ok = cached_t
            if not dtype_ok:
                issues.append(f"Line {idx} in '{filename}': invalid Webdyn data type '{dtype}'")

            # Address
            addr = row[2].strip()
            if not addr:
                issues.append(f"Line {idx} in '{filename}': empty address")
                addr_ok = False
            elif (
                width is not None
                and addr.isascii()
                and addr.isdigit()
                and (addr == "0" or addr[0] != "0")
            ):
                addr_ok = int(addr) <= 65536 - width
                if not addr_ok:
                    issues.append(
                        f"Line {idx} in '{filename}': invalid address '{addr}' for type '{dtype}'"
                    )
            else:
                addr_ok = Generator.validate_address(addr, dtype, strict=True)
                if not addr_ok:
                    issues.append(
                        f"Line {idx} in '{filename}': invalid address '{addr}' for type '{dtype}'"
                    )

            # Action Code
            action = row[10].strip()
            if action not in VALID_ACTIONS:
                issues.append(f"Line {idx} in '{filename}': invalid Webdyn action code '{action}'")

            # SunPM Tag
            tag = row[6].strip()
            if tag:
                if tag in _UNIQUE_PHYSICAL_TAGS:
                    if tag in seen_single_tags:
                        issues.append(
                            f"Line {idx} in '{filename}': duplicate unique physical tag '{tag}'"
                        )
                    seen_single_tags.add(tag)

            # Unified Step-4 strict checks (eliminates redundant validate_csv_text_detailed pass)
            if use_fast_unified and valid_header_strict:
                strict_reg_idx += 1
                line_num = idx + 1
                if row[0] != str(strict_reg_idx):
                    extra_strict_errors.append(
                        f"Webdyn validation error L{line_num}: Expected one-based index {strict_reg_idx}"
                    )
                if fc not in VALID_FUNCTION_CODES:
                    extra_strict_errors.append(
                        f"Webdyn validation error L{line_num}: Line {line_num}: "
                        f"Invalid Info1 '{row[1]}' (expected 1, 2, 3, or 4)."
                    )
                if tag:
                    if tag in seen_tags_strict:
                        extra_strict_errors.append(
                            f"Webdyn validation error L{line_num}: Line {line_num}: "
                            f"Fatal Error - Duplicate Tag '{tag}' (previously at line {seen_tags_strict[tag]})."
                        )
                    else:
                        seen_tags_strict[tag] = line_num
                if not dtype_ok:
                    extra_strict_errors.append(
                        f"Webdyn validation error L{line_num}: Line {line_num}: Invalid Type '{row[3]}'."
                    )
                if not addr_ok:
                    extra_strict_errors.append(
                        f"Webdyn validation error L{line_num}: Line {line_num}: "
                        f"Invalid address or range '{row[2]}' for Type '{row[3]}'."
                    )
                if action not in VALID_ACTIONS or (tag.startswith("CMD_") and action not in {"0", "1"}):
                    extra_strict_errors.append(
                        f"Webdyn validation error L{line_num}: Line {line_num}: Invalid Action '{action}'."
                    )
                for coef_idx, coef_name in ((7, "CoefA"), (8, "CoefB")):
                    if not _is_valid_coef_fast(row[coef_idx]):
                        extra_strict_errors.append(
                            f"Webdyn validation error L{line_num}: Line {line_num}: "
                            f"Non-numeric {coef_name} '{row[coef_idx].strip()}'."
                        )

        if use_fast_unified:
            issues.extend(extra_strict_errors)

    except (csv.Error, ValueError, TypeError) as e:
        issues.append(f"Error parsing CSV '{filename}': {e}")
        return False, issues, None

    if not use_fast_unified:
        val_rep = gen.validate_csv_text_detailed(
            text, filename=filename, strict=True, strict_overlap=False, check_overlap=False
        )
        if not val_rep.is_valid:
            for iss in val_rep.issues:
                if iss.severity == "ERROR":
                    issues.append(f"Webdyn validation error L{iss.line}: {iss.message}")

    is_valid = len(issues) == 0
    if cache_key is not None:
        with _PILLARS_CACHE_LOCK:
            _PILLARS_CACHE[cache_key] = (is_valid, tuple(issues))
            _PILLARS_CACHE.move_to_end(cache_key)
            if len(_PILLARS_CACHE) > _PILLARS_CACHE_MAX:
                _PILLARS_CACHE.popitem(last=False)

    return is_valid, issues, data_rows_out


def verify_file_pillars(
    file_path: Path,
    strict_crlf: bool = False,
    *,
    check_filename: bool = True,
    generator: Generator | None = None,
) -> tuple[bool, list[str]]:
    """
    Rigorously verifies a candidate definition file against the 5 production pillars.
    Returns (is_valid, list_of_issues).
    """
    is_valid, issues, _ = _verify_file_pillars_core(
        file_path,
        strict_crlf=strict_crlf,
        check_filename=check_filename,
        generator=generator,
        return_data_rows=False,
    )
    return is_valid, issues
