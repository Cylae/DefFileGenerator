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

import csv
import io
import re
from pathlib import Path

from DefFileGenerator.core.models import ALLOWED_ACTIONS, MAX_DOCUMENT_INPUT_BYTES
from DefFileGenerator.def_gen import Generator

_DEFAULT_GENERATOR = Generator()

VALID_PREFIXES = {"INV", "MET", "SEN", "BAT", "COM", "OTH"}
VALID_ACTIONS = set(ALLOWED_ACTIONS)
VALID_FUNCTION_CODES = {"1", "2", "3", "4"}

NAMING_PATTERN = re.compile(
    r"^(INV|MET|SEN|BAT|COM|OTH)_([A-Za-z0-9\-]+)_([A-Za-z0-9\.\-_]+)\.csv$"
)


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
    issues: list[str] = []

    # 1. Naming Check
    filename = file_path.name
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
            for bad_suffix in (
                "_2.csv",
                "_Test.csv",
                "_draft.csv",
                "_wip.csv",
                "_old.csv",
                "_copy.csv",
            ):
                if filename.lower().endswith(bad_suffix.lower()):
                    issues.append(
                        f"Forbidden artifact suffix '{bad_suffix}' in filename '{filename}'"
                    )

    # 2. BOM, Encoding & Line Endings Check
    text: str | None = None
    try:
        file_size = file_path.stat().st_size
        if file_size > MAX_DOCUMENT_INPUT_BYTES:
            issues.append(
                f"File '{filename}' exceeds maximum allowed size ({MAX_DOCUMENT_INPUT_BYTES} bytes)"
            )
            return False, issues
        file_bytes = file_path.read_bytes()
        if file_bytes.startswith(b"\xef\xbb\xbf"):
            issues.append(f"File '{filename}' contains prohibited UTF-8 BOM")
        try:
            text = file_bytes.decode("utf-8")
        except UnicodeDecodeError as e:
            issues.append(f"File '{filename}' is not valid UTF-8: {e}")

        if strict_crlf:
            if b"\r\r\n" in file_bytes:
                issues.append(f"File '{filename}' contains corrupted double CR (\\r\\r\\n)")
            remaining = file_bytes.replace(b"\r\n", b"")
            if b"\r" in remaining or b"\n" in remaining:
                issues.append(f"File '{filename}': bare CR or LF without CRLF (must use CRLF)")
    except OSError as e:
        issues.append(f"Cannot read file '{filename}': {e}")
        return False, issues

    if text is None:
        return False, issues

    # 3. CSV Parsing & Row-Level Checks (reuse already-decoded UTF-8 text)
    try:
        reader = csv.reader(io.StringIO(text, newline=""), delimiter=";")
        header = next(reader, None)
        if header is None:
            issues.append(f"File '{filename}' is empty")
            return False, issues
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

        rows = list(reader)
        if not rows:
            issues.append(f"File '{filename}' has no register rows")
            return False, issues

        seen_single_tags: set[str] = set()

        for idx, row in enumerate(rows, 1):
            if len(row) != 11:
                issues.append(f"Line {idx} in '{filename}': expected 11 columns, got {len(row)}")
                continue

            # Index
            if row[0] != str(idx):
                issues.append(f"Line {idx} in '{filename}': index mismatch '{row[0]}' != {idx}")

            # Function Code
            fc = row[1].strip()
            if fc not in VALID_FUNCTION_CODES:
                issues.append(f"Line {idx} in '{filename}': invalid Modbus function code '{fc}'")

            # Data Type
            dtype = row[3].strip()
            if not Generator.is_canonical_type(dtype):
                issues.append(f"Line {idx} in '{filename}': invalid Webdyn data type '{dtype}'")

            # Address
            addr = row[2].strip()
            if not addr:
                issues.append(f"Line {idx} in '{filename}': empty address")
            elif not Generator.validate_address(addr, dtype, strict=True):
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
                if tag in (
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
                ):
                    if tag in seen_single_tags:
                        issues.append(
                            f"Line {idx} in '{filename}': duplicate unique physical tag '{tag}'"
                        )
                    seen_single_tags.add(tag)

    except (csv.Error, ValueError, TypeError) as e:
        issues.append(f"Error parsing CSV '{filename}': {e}")
        return False, issues

    # 4. Webdyn Generator Detailed Validation (reuse already-decoded text to avoid 2 extra opens)
    gen = generator if generator is not None else _DEFAULT_GENERATOR
    val_rep = gen.validate_csv_text_detailed(
        text, filename=filename, strict=True, strict_overlap=False, check_overlap=False
    )
    if not val_rep.is_valid:
        for iss in val_rep.issues:
            if iss.severity == "ERROR":
                issues.append(f"Webdyn validation error L{iss.line}: {iss.message}")

    return len(issues) == 0, issues
