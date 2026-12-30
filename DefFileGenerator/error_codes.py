"""Canonical stable error-code catalog for DefFileGenerator validators.

Provides a single source of truth for validation issue codes emitted across
``DefFileGenerator.def_gen``, ``DefFileGenerator.production_governor``, and
``DefFileGenerator.webdynsun_ini``, plus deterministic Markdown generation for
``docs/error-codes.md``.
"""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class ErrorCodeSpec:
    """Metadata describing one stable validation error or warning code."""

    code: str
    severity: str
    subsystem: str
    rule_id: str
    summary: str
    remediation: str


ERROR_CODE_CATALOG: dict[str, ErrorCodeSpec] = {
    "FILE_NOT_FOUND": ErrorCodeSpec(
        code="FILE_NOT_FOUND",
        severity="ERROR",
        subsystem="def_gen",
        rule_id="IO-001",
        summary="Target definition CSV file does not exist.",
        remediation="Verify the input file path before running validation.",
    ),
    "IO_ERROR": ErrorCodeSpec(
        code="IO_ERROR",
        severity="ERROR",
        subsystem="def_gen",
        rule_id="IO-002",
        summary="Definition CSV could not be read or decoded cleanly.",
        remediation="Check file permissions, encoding (UTF-8 without BOM), and CSV syntax.",
    ),
    "INVALID_HEADER": ErrorCodeSpec(
        code="INVALID_HEADER",
        severity="ERROR",
        subsystem="def_gen",
        rule_id="SCHEMA-001",
        summary="CSV header row is missing, has != 11 columns, or uses a deprecated protocol.",
        remediation="Use 'Modbus;<Category>;<Manufacturer>;<Model>;<ForcedWrite>;;;;;;'.",
    ),
    "INVALID_INFO1": ErrorCodeSpec(
        code="INVALID_INFO1",
        severity="ERROR",
        subsystem="def_gen",
        rule_id="MODBUS-001",
        summary="Info1 Modbus function code is not in {1, 2, 3, 4}.",
        remediation="Map register space strictly to FC 1 (Coil), 2 (Discrete), 3 (Holding), or 4 (Input).",
    ),
    "INVALID_ADDRESS": ErrorCodeSpec(
        code="INVALID_ADDRESS",
        severity="ERROR",
        subsystem="def_gen",
        rule_id="MODBUS-002",
        summary="Info2 address is empty, non-decimal, out of 0..65535 bounds, or overflows with register width.",
        remediation="Normalize to 0..65535 decimal (or valid compound <addr>_<len> / <addr>_<bit>_<len>).",
    ),
    "EMPTY_TYPE": ErrorCodeSpec(
        code="EMPTY_TYPE",
        severity="ERROR",
        subsystem="def_gen",
        rule_id="TYPE-001",
        summary="Info3 data type column is empty.",
        remediation="Specify a valid Webdyn type (U16, I16, U32, I32, F32, BITS, STR<N>, etc.).",
    ),
    "INVALID_TYPE": ErrorCodeSpec(
        code="INVALID_TYPE",
        severity="ERROR",
        subsystem="def_gen",
        rule_id="TYPE-002",
        summary="Info3 data type is not a supported WebdynSunPM type or swap suffix.",
        remediation="Use canonical types (U8/I8/U16/I16/U32/I32/U64/I64/F32/F64 with optional _W/_B/_WB, BITS, STRING, STR<N>, RAW, IP, IPV6, MAC).",
    ),
    "INVALID_COEF": ErrorCodeSpec(
        code="INVALID_COEF",
        severity="ERROR",
        subsystem="def_gen",
        rule_id="MATH-001",
        summary="CoefA scaling multiplier is non-numeric, NaN, or Infinity.",
        remediation="Provide a finite non-zero decimal multiplier in CoefA.",
    ),
    "ZERO_COEF_A": ErrorCodeSpec(
        code="ZERO_COEF_A",
        severity="WARNING",
        subsystem="def_gen",
        rule_id="MATH-003",
        summary="A zero CoefA hides changes in the measured register.",
        remediation="Check the scaling rule against the source protocol before using the reading.",
    ),
    "INVALID_OFFSET": ErrorCodeSpec(
        code="INVALID_OFFSET",
        severity="ERROR",
        subsystem="def_gen",
        rule_id="MATH-002",
        summary="CoefB additive offset is non-numeric, NaN, or Infinity.",
        remediation="Provide a finite decimal offset in CoefB (default 0.000000).",
    ),
    "INVALID_ACTION": ErrorCodeSpec(
        code="INVALID_ACTION",
        severity="ERROR",
        subsystem="def_gen",
        rule_id="ACTION-001",
        summary="Action code (col 11) is outside allowed WebdynSunPM action codes.",
        remediation="Use valid WebdynSunPM action codes (0, 1, 2, 4, 6, 7, 8, 9, 10; 0..12 in production).",
    ),
    "DUPLICATE_TAG": ErrorCodeSpec(
        code="DUPLICATE_TAG",
        severity="ERROR",
        subsystem="def_gen",
        rule_id="TAG-001",
        summary="A unique single-instance SunPM tag appears more than once in the same file.",
        remediation="Keep unique tags (P_AC, Q_AC, S_AC, P_DC, FREQ, PF, E_TOT, E_DAY, MODEL, SERIAL) on one primary row.",
    ),
    "ADDRESS_OVERLAP": ErrorCodeSpec(
        code="ADDRESS_OVERLAP",
        severity="WARNING",
        subsystem="def_gen",
        rule_id="MODBUS-003",
        summary="Register address span overlaps another row in the same Modbus function code.",
        remediation="Verify whether the overlap is an intentional bit/word view or a duplicate/off-by-one address.",
    ),
    "PILLAR_NAMING_PATTERN": ErrorCodeSpec(
        code="PILLAR_NAMING_PATTERN",
        severity="ERROR",
        subsystem="production_governor",
        rule_id="PILLAR-001",
        summary="Production filename violates <PREFIX>_<Manufacturer>_<Model>.csv naming rules.",
        remediation="Rename to <INV|MET|SEN|BAT|COM|OTH>_<Manufacturer>_<Model>.csv without double underscores or draft suffixes.",
    ),
    "PILLAR_UTF8_BOM": ErrorCodeSpec(
        code="PILLAR_UTF8_BOM",
        severity="ERROR",
        subsystem="production_governor",
        rule_id="PILLAR-002",
        summary="File starts with a prohibited UTF-8 BOM (EF BB BF).",
        remediation="Re-encode strictly as UTF-8 without BOM.",
    ),
    "PILLAR_INVALID_UTF8": ErrorCodeSpec(
        code="PILLAR_INVALID_UTF8",
        severity="ERROR",
        subsystem="production_governor",
        rule_id="PILLAR-003",
        summary="File contains invalid UTF-8 byte sequences.",
        remediation="Convert source text cleanly to UTF-8 without BOM.",
    ),
    "PILLAR_CRLF_REQUIRED": ErrorCodeSpec(
        code="PILLAR_CRLF_REQUIRED",
        severity="ERROR",
        subsystem="production_governor",
        rule_id="PILLAR-004",
        summary="File contains bare LF or corrupted double CR (\\r\\r\\n) instead of strict CRLF.",
        remediation="Normalize line endings strictly to CRLF (\\r\\n).",
    ),
    "PILLAR_EMPTY_FILE": ErrorCodeSpec(
        code="PILLAR_EMPTY_FILE",
        severity="ERROR",
        subsystem="production_governor",
        rule_id="PILLAR-005",
        summary="Definition file is empty or contains no register rows.",
        remediation="Generate at least one verified register row.",
    ),
    "PILLAR_COLUMN_COUNT": ErrorCodeSpec(
        code="PILLAR_COLUMN_COUNT",
        severity="ERROR",
        subsystem="production_governor",
        rule_id="PILLAR-006",
        summary="Header or data row does not contain exactly 11 semicolon-delimited columns.",
        remediation="Ensure every row has 11 fields and sanitize embedded semicolons.",
    ),
    "PILLAR_INDEX_MISMATCH": ErrorCodeSpec(
        code="PILLAR_INDEX_MISMATCH",
        severity="ERROR",
        subsystem="production_governor",
        rule_id="PILLAR-007",
        summary="Row Index (col 0) is not strictly sequential 1..N.",
        remediation="Re-index rows sequentially from 1 to N.",
    ),
    "PILLAR_PARSE_ERROR": ErrorCodeSpec(
        code="PILLAR_PARSE_ERROR",
        severity="ERROR",
        subsystem="production_governor",
        rule_id="PILLAR-008",
        summary="CSV stream could not be parsed cleanly.",
        remediation="Check quoting, delimiters, and control characters.",
    ),
    "INI_IO_ERROR": ErrorCodeSpec(
        code="INI_IO_ERROR",
        severity="ERROR",
        subsystem="webdynsun_ini",
        rule_id="INI-001",
        summary="Companion WebdynSun Classic .ini file could not be read or decoded as UTF-8.",
        remediation="Regenerate the companion .ini via 'deffilegen catalog regenerate-ini'.",
    ),
    "INI_UTF8_BOM": ErrorCodeSpec(
        code="INI_UTF8_BOM",
        severity="ERROR",
        subsystem="webdynsun_ini",
        rule_id="INI-002",
        summary="Classic .ini file contains prohibited UTF-8 BOM.",
        remediation="Persist .ini as UTF-8 without BOM.",
    ),
    "INI_CRLF_REQUIRED": ErrorCodeSpec(
        code="INI_CRLF_REQUIRED",
        severity="ERROR",
        subsystem="webdynsun_ini",
        rule_id="INI-003",
        summary="Classic .ini file does not use strict CRLF line endings.",
        remediation="Normalize .ini line endings strictly to CRLF (\\r\\n).",
    ),
    "INI_SCHEMA_INVALID": ErrorCodeSpec(
        code="INI_SCHEMA_INVALID",
        severity="ERROR",
        subsystem="webdynsun_ini",
        rule_id="INI-004",
        summary="Classic .ini file is missing required Modbus_RequestsTables or Modbus_VariablesTables sections or field counts.",
        remediation="Regenerate with convert_sunpm_csv_to_webdynsun_ini().",
    ),
    "INI_REQUEST_BOUNDS": ErrorCodeSpec(
        code="INI_REQUEST_BOUNDS",
        severity="ERROR",
        subsystem="webdynsun_ini",
        rule_id="INI-005",
        summary="Classic .ini request start/count exceeds 0..65535 or 1..125 register limits.",
        remediation="Coalesce requests within 1..125 registers and 0..65535 span.",
    ),
    "INI_VARIABLE_INVALID": ErrorCodeSpec(
        code="INI_VARIABLE_INVALID",
        severity="ERROR",
        subsystem="webdynsun_ini",
        rule_id="INI-006",
        summary="Classic .ini variable row has invalid varType, varSigned, varPosition, or varAction.",
        remediation="Use valid WebdynSun Classic variable types (1..10), signedness (1..2), and actions (0,1,2,4,8).",
    ),
    "E_PDF_SCANNED_OCR_REQUIRED": ErrorCodeSpec(
        code="E_PDF_SCANNED_OCR_REQUIRED",
        severity="ERROR",
        subsystem="extractors",
        rule_id="OCR-001",
        summary="PDF contains no extractable text or vector tables (scanned raster PDF) and OCR is unavailable or disabled.",
        remediation="Install the optional OCR extra ('pip install .[ocr]') and enable OCR extraction, or provide a text-searchable PDF.",
    ),
    "E_LIVE_READ_ONLY_VIOLATION": ErrorCodeSpec(
        code="E_LIVE_READ_ONLY_VIOLATION",
        severity="ERROR",
        subsystem="virtual_lab",
        rule_id="LIVE-001",
        summary="Write operation or mismatched target attempted while live prober is in read-only or target-pinned mode.",
        remediation="Keep allow_writes=False for read-only commissioning, or explicitly opt in with a matching pinned TargetIdentity.",
    ),
    "E_RTU_DEPENDENCY_MISSING": ErrorCodeSpec(
        code="E_RTU_DEPENDENCY_MISSING",
        severity="ERROR",
        subsystem="virtual_lab",
        rule_id="LIVE-002",
        summary="Modbus RTU transport requires the optional 'pyserial' package, which is not installed.",
        remediation="Install pyserial (e.g. 'pip install pyserial') or use Modbus TCP transport.",
    ),
}


def get_error_code_spec(code: str) -> ErrorCodeSpec | None:
    """Return the specification for a stable error code, or None if unknown."""
    return ERROR_CODE_CATALOG.get(code.strip())


def render_error_codes_markdown() -> str:
    """Render the canonical error-code catalog as deterministic Markdown."""
    lines = [
        "# Validation Error-Code Catalog",
        "",
        "Generated from [`DefFileGenerator/error_codes.py`](../DefFileGenerator/error_codes.py). "
        "Do not edit manually; regenerate via `python -m DefFileGenerator.error_codes`.",
        "",
        "| Code | Severity | Subsystem | Rule ID | Summary | Remediation |",
        "|---|---|---|---|---|---|",
    ]
    for code in sorted(ERROR_CODE_CATALOG):
        spec = ERROR_CODE_CATALOG[code]
        lines.append(
            f"| `{spec.code}` | `{spec.severity}` | `{spec.subsystem}` | `{spec.rule_id}` "
            f"| {spec.summary} | {spec.remediation} |"
        )
    lines.append("")
    return "\n".join(lines)


if __name__ == "__main__":
    print(render_error_codes_markdown(), end="")
