#!/usr/bin/env python3
"""
WebdynSunPM Definition File Generator and Validator.

This module provides the core domain logic for generating, processing, and
validating WebdynSunPM definition CSV files from extracted Modbus registers.

Key Capabilities:
    - Normalizes non-standard vendor data types into valid WebdynSunPM type codes.
    - Resolves addresses, address offsets, and bit-level slicing.
    - Detects address collisions and overlaps using an O(log N) bisect interval search.
    - Sanitizes all CSV text fields against formula injection and multiline splitting.
    - Writes valid definition files atomically using temporary files and fsync.
    - Validates generated and existing definition CSV files against strict Modbus rules.
"""

from __future__ import annotations

import argparse
import bisect
import codecs
import csv
import functools
import io
import itertools
import logging
import math
import os
import re
import sys
import tempfile
import unicodedata
from collections.abc import Iterable, Iterator
from contextlib import nullcontext, suppress
from dataclasses import dataclass, field
from typing import IO, Any

if __package__:
    from .io_utils import (
        _atomic_replace,
        paths_refer_to_same_file,
        staged_text_output,
        version_ledger_path,
    )
else:
    from io_utils import (  # type: ignore[import-not-found, no-redef]
        _atomic_replace,
        paths_refer_to_same_file,
        staged_text_output,
        version_ledger_path,
    )

# -----------------------------------------------------------------------------
# Modbus & WebdynSunPM Domain Constants
# -----------------------------------------------------------------------------

# WebdynSunPM Modbus Info1 Function Codes
MODBUS_COIL = "1"  # Read/Write 1-bit Coil (Modbus FC 01, 05, 15)
MODBUS_DISCRETE = "2"  # Read-Only 1-bit Discrete Input (Modbus FC 02)
MODBUS_HOLDING = "3"  # Read/Write 16-bit Holding Register (Modbus FC 03, 06, 16)
MODBUS_INPUT = "4"  # Read-Only 16-bit Input Register (Modbus FC 04)

# Modbus Standard Address Boundaries
MIN_MODBUS_ADDRESS = 0
MAX_MODBUS_ADDRESS = 65535
DEFAULT_BITS_REGISTER_WIDTH = 16  # Modbus registers are 16-bit words
MAX_DOCUMENT_INPUT_BYTES = 128 * 1024 * 1024

# WebdynSunPM Action Permissions (Field 11)
ACTION_WRITE_ONLY = "1"
ACTION_READ_ONLY = "4"

# Allowed Action Codes accepted by WebdynSunPM firmware
ALLOWED_ACTIONS = frozenset({"0", "1", "2", "4", "6", "7", "8", "9", "10"})
_READ_ACTIONS = frozenset({"R", "READ", "RO", "READ-ONLY", "READ ONLY", "4"})
_WRITE_ACTIONS = frozenset(
    {"RW", "W", "WRITE", "READ/WRITE", "READ-WRITE", "R/W", "WO", "WRITE-ONLY", "WRITE ONLY", "1"}
)

# -----------------------------------------------------------------------------
# Pre-compiled Regular Expressions (High-Throughput Parsing)
# -----------------------------------------------------------------------------

RE_TYPE_NUMERIC = re.compile(r"^([UI](8|16|32|64)|F(32|64))(_(W|B|WB))?$", re.IGNORECASE)
RE_TYPE_STR_CONV = re.compile(r"^STR(\d+)$", re.IGNORECASE)
RE_ADDR_STRING = re.compile(r"^([0-9A-F]+|0x[0-9A-F]+|[0-9A-F]+h|-?\d+)_(\d+)$", re.IGNORECASE)
RE_ADDR_BITS = re.compile(r"^([0-9A-F]+|0x[0-9A-F]+|[0-9A-F]+h|-?\d+)_(\d+)_(\d+)$", re.IGNORECASE)
RE_ADDR_BYTE = re.compile(r"^([0-9A-F]+|0x[0-9A-F]+|[0-9A-F]+h|-?\d+)_([01])$", re.IGNORECASE)
RE_ADDR_INT = re.compile(r"^([0-9A-F]+|0x[0-9A-F]+|[0-9A-F]+h|-?\d+)$", re.IGNORECASE)
RE_COUNT_16_8 = re.compile(r"^([UI](16|8)(_(W|B|WB))?|BITS)$", re.IGNORECASE)
RE_COUNT_32 = re.compile(r"^([UI]32(_(W|B|WB))?|F32(_(W|B|WB))?|IP)$", re.IGNORECASE)
RE_COUNT_64 = re.compile(r"^([UI]64(_(W|B|WB))?|F64(_(W|B|WB))?)$", re.IGNORECASE)

_CLEAN_TYPE_RE = re.compile(r"[^a-z0-9_]+")
_ADDR_RANGE_RE = re.compile(
    r"^([^\s~.\u2013\u2014]+?)\s*(?:~|\.\.|\s+[-\u2013\u2014]\s+|[-\u2013\u2014](?=[0-9a-fA-FxX]))"
)
_ADDR_GROUPING_COMMA_RE = re.compile(r"(?<=\d),(?=\d{3}(?!\d))")
_ADDR_HEX_MATCH_RE = re.compile(r"^-?[0-9A-Fa-f]+$")
_ADDR_CLEAN_BITFIELD_RE = re.compile(r"_(wb|b|w)$|\b(swap|big endian|big|word)\b")
_ADDR_BITFIELD_MATCH_RE = re.compile(r"^bitfield(8|16|32|64)$")
_ADDR_STRING_MATCH_RE = re.compile(r"^(?:string|str)[\[\(\*x_]?\s*(\d+)[\]\)]?$")
_COLLAPSE_WHITESPACE_RE = re.compile(r"\s+")
_UNICODE_LINE_BREAK_RE = re.compile(r"[\r\n\x0b\x0c\x1c-\x1e\x85\u2028\u2029]+")
_DIGIT_SPLIT_RE = re.compile(r"([a-zA-Z0-9])\s+(\d+)\b")
_WORD_SWAP_RE = re.compile(
    r"(_w\b|_w$|\bword\s*swap\b|\bword-swap\b|(?:float\d*|f\d+|u\d+|i\d+|int\d*|uint\d*)\s+word\b)"
)
_BYTE_SWAP_RE = re.compile(r"(_b\b|_b$|\bbyte\s*swap\b|\bbyte-swap\b)")
_TAG_BASE_RE = re.compile(r"[^a-z0-9_]")
_VALID_IDENTIFIER = re.compile(r"[A-Za-z][A-Za-z0-9_]*")
_PLACEHOLDER_NAME = re.compile(
    r"(?:reserve[d]?|pad(?:ding)?|dummy)(?:[\s_#-]*[0-9]+)?", re.IGNORECASE
)
_MULTI_UNDERSCORE_RE = re.compile(r"_+")
_GROUPED_US_RE = re.compile(r"[+-]?[1-9][0-9]{0,2}(?:,[0-9]{3})+(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?")
_GROUPED_EU_RE = re.compile(r"[+-]?[1-9][0-9]{0,2}(?:\.[0-9]{3})+,[0-9]+(?:[eE][+-]?[0-9]+)?")
_TRAILING_NON_DIGIT_RE = re.compile(r"[^\d_]+$")
_STR_MATCH_RE = re.compile(r"(?:string|t_str)\s*(\d+)")
_ASCII_BYTES_RE = re.compile(r"\bascii\s*\(\s*(\d+)\s*bytes?\s*\)")

# Pre-compiled Type Synonyms Table (ordered by specificity)
TYPE_SYNONYMS_COMPILED: tuple[tuple[re.Pattern[str], str], ...] = (
    (
        re.compile(r"unsigned\s*(?:int(?:eger)?)?\s*64|uint64|\bu64\b|\bint64u\b"),
        "U64",
    ),
    (
        re.compile(r"signed\s*(?:int(?:eger)?)?\s*64|sint64|\bint64\b|\bi64\b|\bs64\b|\bint64s\b"),
        "I64",
    ),
    (re.compile(r"\bunsigned\s*long(?:\s*int)?\b|\bulong\b|\buint32_t\b"), "U32"),
    (re.compile(r"\bsigned\s*long(?:\s*int)?\b|\bslong\b|\blong(?:\s*int)?\b|\bint32_t\b"), "I32"),
    (re.compile(r"unsigned\s*(?:int(?:eger)?)?\s*32|uint32|\bu32\b|\bint32u\b"), "U32"),
    (
        re.compile(r"signed\s*(?:int(?:eger)?)?\s*32|sint32|\bint32\b|\bi32\b|\bs32\b|\bint32s\b"),
        "I32",
    ),
    (re.compile(r"\bunsigned\s*short(?:\s*int)?\b|\bushort\b|\buint16_t\b"), "U16"),
    (
        re.compile(r"\bsigned\s*short(?:\s*int)?\b|\bsshort\b|\bshort(?:\s*int)?\b|\bint16_t\b"),
        "I16",
    ),
    (re.compile(r"unsigned\s*(?:int(?:eger)?)?\s*16|uint16|\bu16\b|\bint16u\b"), "U16"),
    (
        re.compile(r"signed\s*(?:int(?:eger)?)?\s*16|sint16|\bint16\b|\bi16\b|\bs16\b|\bint16s\b"),
        "I16",
    ),
    (re.compile(r"\bunsigned\s*char\b|\buchar\b|\buint8_t\b"), "U8"),
    (re.compile(r"\bsigned\s*char\b|\bschar\b"), "I8"),
    (re.compile(r"unsigned\s*(?:int(?:eger)?)?\s*8|uint8|\bu8\b|\bint8u\b"), "U8"),
    (re.compile(r"signed\s*(?:int(?:eger)?)?\s*8|sint8|\bint8\b|\bi8\b|\bs8\b|\bint8s\b"), "I8"),
    (re.compile(r"^(?:32\s*[-_]?\s*bit\s*)hex$|^hex32$"), "U32"),
    (re.compile(r"^(?:16\s*[-_]?\s*bit\s*)?hex(?:16)?$"), "U16"),
    (re.compile(r"\bdouble\s*word\b|\bdoubleword\b|word\s*-\s*double\s*word"), "U32"),
    (re.compile(r"float64|double|\bf64\b|64\s*[-_]?\s*bit\s*(?:ieee\s*[-_]?\s*754|fp\b)"), "F64"),
    (
        re.compile(r"float32|float|\bf32\b|(?:32\s*[-_]?\s*bit\s*)?(?:ieee\s*[-_]?\s*754|fp\b)"),
        "F32",
    ),
    (re.compile(r"\b64\s*[-_]?\s*bits?\s+unsigned(?:\s+int(?:eger)?)?\b"), "U64"),
    (
        re.compile(r"\b64\s*[-_]?\s*bits?\s+(?:signed(?:\s+int(?:eger)?)?|int(?:eger)?)\b"),
        "I64",
    ),
    (re.compile(r"\b32\s*[-_]?\s*bits?\s+unsigned(?:\s+int(?:eger)?)?\b"), "U32"),
    (
        re.compile(r"\b32\s*[-_]?\s*bits?\s+(?:signed(?:\s+int(?:eger)?)?|int(?:eger)?)\b"),
        "I32",
    ),
    (re.compile(r"\b16\s*[-_]?\s*bits?\s+unsigned(?:\s+int(?:eger)?)?\b"), "U16"),
    (
        re.compile(r"\b16\s*[-_]?\s*bits?\s+(?:signed(?:\s+int(?:eger)?)?|int(?:eger)?)\b"),
        "I16",
    ),
    (re.compile(r"\b8\s*[-_]?\s*bits?\s+unsigned(?:\s+int(?:eger)?)?\b"), "U8"),
    (
        re.compile(r"\b8\s*[-_]?\s*bits?\s+(?:signed(?:\s+int(?:eger)?)?|int(?:eger)?)\b"),
        "I8",
    ),
    (
        re.compile(r"\b(bit32|bitmap32|bits32|bit16|bitmap16|bits16|bit|bits|bitmap)\b"),
        "BITS",
    ),
    (re.compile(r"\bqword\b"), "U64"),
    (re.compile(r"\bdword\b"), "U32"),
    (re.compile(r"\bword\b|\buword\b"), "U16"),
    (re.compile(r"\bbyte\b|\bubyte\b"), "U8"),
    (re.compile(r"^unsigned\s*(?:int(?:eger)?)?$|^uint$|^unsigned$"), "U16"),
    (re.compile(r"^signed\s*(?:int(?:eger)?)?$|^sint$|^int$"), "I16"),
    (re.compile(r"\bdate\s*time\b|\bdatetime\b"), "U32"),
    (re.compile(r"\b(?:ip4|ipv4)\b"), "IP"),
    (re.compile(r"\b(?:ip6|ipv6)\b"), "IPV6"),
    # SunSpec Alliance, standard industrial & multilingual data types
    (re.compile(r"^sunssf$"), "I16"),
    (re.compile(r"^acc32$"), "U32"),
    (re.compile(r"^acc64$"), "U64"),
    (re.compile(r"^pad$"), "U16"),
    (re.compile(r"^enum16$"), "U16"),
    (re.compile(r"^enum32$"), "U32"),
    (re.compile(r"^bool(?:ean)?$"), "BITS"),
    (re.compile(r"^single$"), "F32"),
    (re.compile(r"^raw16$"), "U16"),
    (re.compile(r"^analog(?:ical)?$"), "I16"),
    (re.compile(r"^bit\s*significant.*$"), "U16"),
    (re.compile(r"^exponential$"), "I16"),
)

# Characters to strip when inspecting text for CSV formula injection
_CSV_STRIP_CHARS = (
    " \t\n\r\v\f\u00a0\u0085\u00ad\u1680\u180e\ufeff\u3000"
    + "".join(chr(c) for c in range(0x2000, 0x200F + 1))
    + "".join(chr(c) for c in range(0x2028, 0x202F + 1))
    + "".join(chr(c) for c in range(0x205F, 0x206F + 1))
)

# Leading whitespace/zero-width characters that spreadsheet apps ignore before executing formulas
_CSV_PREFIX_TRIGGERS: frozenset[str] = frozenset(
    "\t\r\n\u00a0\u0085\u00ad\u1680\u180e\ufeff\u3000"
    + "".join(chr(c) for c in range(0x2000, 0x200F + 1))
    + "".join(chr(c) for c in range(0x2028, 0x202F + 1))
    + "".join(chr(c) for c in range(0x205F, 0x206F + 1))
)
_CSV_FORMULA_CHARS: frozenset[str] = frozenset(
    {"=", "+", "-", "@", "|", "%", "\uff1d", "\uff0b", "\uff0d", "\uff20"}
)
_CSV_FULLWIDTH_TRIGGERS: tuple[str, ...] = ("\uff1d", "\uff0b", "\uff0d", "\uff20")

MODBUS_VALID_INFO1: frozenset[str] = frozenset(
    {MODBUS_COIL, MODBUS_DISCRETE, MODBUS_HOLDING, MODBUS_INPUT}
)

_EXACT_REG_COUNTS: dict[str, int] = {
    "U16": 1,
    "I16": 1,
    "U8": 1,
    "I8": 1,
    "BITS": 1,
    "U32": 2,
    "I32": 2,
    "F32": 2,
    "IP": 2,
    "U64": 4,
    "I64": 4,
    "F64": 4,
    "MAC": 3,
    "IPV6": 8,
}

_VALID_SPECIAL_TYPES: frozenset[str] = frozenset({"STRING", "BITS", "IP", "IPV6", "MAC", "RAW"})
_COMMON_VALID_NUMERIC: frozenset[str] = frozenset(
    {
        "U8",
        "U16",
        "U32",
        "U64",
        "I8",
        "I16",
        "I32",
        "I64",
        "F32",
        "F64",
    }
)

_SHORTHAND_TYPE_MAP: dict[str, str] = {
    "word": "U16",
    "uword": "U16",
    "ushort": "U16",
    "unsignedshort": "U16",
    "dword": "U32",
    "udword": "U32",
    "ulong": "U32",
    "unsignedlong": "U32",
    "qword": "U64",
    "uqword": "U64",
    "byte": "U8",
    "ubyte": "U8",
    "uchar": "U8",
    "unsignedchar": "U8",
    "short": "I16",
    "sshort": "I16",
    "signedshort": "I16",
    "s16": "I16",
    "s32": "I32",
    "s64": "I64",
    "long": "I32",
    "slong": "I32",
    "signedlong": "I32",
    "e16": "U16",
    "enum16": "U16",
    "e32": "U32",
    "enum32": "U32",
    "t_float": "F32",
}

_CANONICAL_TYPE_SET: frozenset[str] = frozenset(
    {
        "u16",
        "u32",
        "i16",
        "i32",
        "s16",
        "s32",
        "u64",
        "i64",
        "f32",
        "f64",
    }
)


# -----------------------------------------------------------------------------
# Helper Utilities
# -----------------------------------------------------------------------------


def peek_generator(
    iterable: Iterable[Any] | None,
) -> tuple[bool, Iterator[Any]]:
    """
    Checks if an iterable contains data without fully consuming it.

    Reconstructs the original stream by prepending the peeked item via itertools.chain.

    Args:
        iterable: Any iterable stream or generator to inspect.

    Returns:
        tuple[bool, Iterator[Any]]: (has_data, reconstructed_iterator).
    """
    if iterable is None:
        return False, iter([])
    it = iter(iterable)
    try:
        first = next(it)
    except StopIteration:
        return False, iter([])
    return True, itertools.chain([first], it)


# -----------------------------------------------------------------------------
# Configuration and Data Models
# -----------------------------------------------------------------------------


@dataclass
class WebdynDefConfig:
    """Configuration options for programmatic definition generation."""

    input_file: str
    output_file: str
    manufacturer: str
    model: str
    protocol: str = "Modbus"
    category: str = "Inverter"
    address_offset: int = 0
    strict_validation: bool = True

    def __post_init__(self) -> None:
        if self.input_file is not None:
            self.input_file = str(self.input_file)
        if self.output_file is not None:
            self.output_file = str(self.output_file)


@dataclass
class CSVHeaderConfig:
    """Header metadata for the first line of a WebdynSunPM definition CSV."""

    manufacturer: str = ""
    model: str = ""
    protocol: str = "Modbus"
    category: str = "Inverter"
    forced_write: str = ""
    encoding: str = "utf-8"


@dataclass
class RegisterEntry:
    """Encapsulates a single Modbus register entry for validation and output."""

    info1: str
    address: str
    dtype: str
    name: str
    line_num: int = 0


@dataclass
class GeneratorConfig:
    """Execution options for CLI and batch generator runs."""

    input_file: str | None = None
    output: str | None = None
    manufacturer: str | None = None
    model: str | None = None
    protocol: str = "Modbus"
    category: str = "Inverter"
    forced_write: str = ""
    template: bool = False
    template_mode: str = "input"  # 'input' or 'definition'
    address_offset: int = 0
    strict_validation: bool | None = None
    encoding: str = "utf-8"
    diagnostics: list[dict[str, Any]] | None = None

    def __post_init__(self) -> None:
        if self.input_file is not None:
            self.input_file = str(self.input_file)
        if self.output is not None:
            self.output = str(self.output)


@dataclass
class ValidationIssue:
    """Details a single error or warning encountered during definition validation."""

    line: int
    severity: str  # "ERROR" or "WARNING"
    code: str
    field: str
    message: str


@dataclass
class ValidationReport:
    """Structured report returned by definition file validation."""

    is_valid: bool
    register_count: int
    issues: list[ValidationIssue]
    stats: dict[str, Any] = field(default_factory=dict)


@functools.lru_cache(maxsize=4096)
def _normalize_address_cached(s: str) -> str:
    """Internal cached helper for resolving compound/hex/range addresses."""
    range_match = _ADDR_RANGE_RE.match(s)
    if range_match:
        s = range_match.group(1).strip()

    if s.endswith(".") and not s.endswith(".."):
        s = s.rstrip(".")

    if s.isdigit() and (not s.startswith("0") or s == "0"):
        return s

    addr_part = s
    # Remove grouping commas (e.g., "30,001" -> "30001")
    addr_part = _ADDR_GROUPING_COMMA_RE.sub("", addr_part)
    if not addr_part:
        return ""

    is_neg = addr_part.startswith("-")
    clean_addr = addr_part[1:] if is_neg else addr_part

    # Check explicit hexadecimal prefix or suffix before 0o/0b so e.g. '0BA1h' is parsed as hex.
    if clean_addr.lower().startswith("0x"):
        try:
            val = int(clean_addr, 16)
            return str(-val if is_neg else val)
        except ValueError:
            return addr_part
    elif clean_addr.lower().endswith("h"):
        try:
            val = int(clean_addr[:-1], 16)
            return str(-val if is_neg else val)
        except ValueError:
            return addr_part
    elif clean_addr.lower().startswith("0o"):
        try:
            val = int(clean_addr, 8)
            return str(-val if is_neg else val)
        except ValueError:
            return addr_part
    elif clean_addr.lower().startswith("0b"):
        try:
            val = int(clean_addr, 2)
            return str(-val if is_neg else val)
        except ValueError:
            return addr_part

    if not addr_part.startswith("0") or addr_part == "0":
        try:
            return str(int(addr_part, 10))
        except ValueError:
            pass

    # Parse bare hexadecimal strings (e.g. "A0", "FFFF", "012") while
    # rejecting common English/Modbus non-address tokens ("DEAD", "BAD", "CAFE", "AC", "DC", "DEC").
    if _ADDR_HEX_MATCH_RE.match(addr_part) and addr_part.upper() not in {
        "DEAD",
        "BAD",
        "CAFE",
        "AC",
        "DC",
        "DEC",
    }:
        try:
            return str(int(addr_part, 16))
        except ValueError:
            return addr_part

    return addr_part


# -----------------------------------------------------------------------------
# Generator Engine Class
# -----------------------------------------------------------------------------


class Generator:
    """
    Core engine responsible for data normalization, validation, and CSV output generation.

    Attributes:
        register_type_map: Mapping from common Modbus register descriptions to Webdyn Info1 codes.
        allowed_actions: Set of permitted WebdynSunPM register action codes.
    """

    def __init__(
        self, strict: bool = False, *, diagnostics: list[dict[str, Any]] | None = None
    ) -> None:
        """
        Initializes the Generator instance.

        Args:
            strict: Whether to enforce strict mode (warnings treated as fatal errors).
        """
        self.register_type_map: dict[str, str] = {
            "coil": MODBUS_COIL,
            "coils": MODBUS_COIL,
            "read coils": MODBUS_COIL,
            "0x01": MODBUS_COIL,
            "fc01": MODBUS_COIL,
            "fc1": MODBUS_COIL,
            "01": MODBUS_COIL,
            "1": MODBUS_COIL,
            "discrete input": MODBUS_DISCRETE,
            "discrete inputs": MODBUS_DISCRETE,
            "read discrete inputs": MODBUS_DISCRETE,
            "discrete register": MODBUS_DISCRETE,
            "discrete registers": MODBUS_DISCRETE,
            "discrete": MODBUS_DISCRETE,
            "0x02": MODBUS_DISCRETE,
            "fc02": MODBUS_DISCRETE,
            "fc2": MODBUS_DISCRETE,
            "02": MODBUS_DISCRETE,
            "2": MODBUS_DISCRETE,
            "holding register": MODBUS_HOLDING,
            "holding registers": MODBUS_HOLDING,
            "read holding registers": MODBUS_HOLDING,
            "holding": MODBUS_HOLDING,
            "0x03": MODBUS_HOLDING,
            "fc03": MODBUS_HOLDING,
            "fc3": MODBUS_HOLDING,
            "03": MODBUS_HOLDING,
            "0x16": MODBUS_HOLDING,
            "0x06": MODBUS_HOLDING,
            "fc06": MODBUS_HOLDING,
            "fc6": MODBUS_HOLDING,
            "06": MODBUS_HOLDING,
            "6": MODBUS_HOLDING,
            "0x10": MODBUS_HOLDING,
            "fc16": MODBUS_HOLDING,
            "fc10": MODBUS_HOLDING,
            "16": MODBUS_HOLDING,
            "10": MODBUS_HOLDING,
            "hr": MODBUS_HOLDING,
            "3": MODBUS_HOLDING,
            "input register": MODBUS_INPUT,
            "input registers": MODBUS_INPUT,
            "read input registers": MODBUS_INPUT,
            "input": MODBUS_INPUT,
            "ir": MODBUS_INPUT,
            "0x04": MODBUS_INPUT,
            "fc04": MODBUS_INPUT,
            "fc4": MODBUS_INPUT,
            "04": MODBUS_INPUT,
            "4": MODBUS_INPUT,
            "fc05": MODBUS_COIL,
            "fc5": MODBUS_COIL,
            "05": MODBUS_COIL,
            "5": MODBUS_COIL,
            "0x05": MODBUS_COIL,
            "fc15": MODBUS_COIL,
            "15": MODBUS_COIL,
            "0x15": MODBUS_COIL,
            "do": MODBUS_COIL,
            "di": MODBUS_DISCRETE,
        }
        self.allowed_actions: list[str] = sorted(ALLOWED_ACTIONS, key=int)
        self.strict = strict
        self.diagnostics = diagnostics

    def _record(self, line: int, code: str, field: str, message: str, **details: Any) -> None:
        """Report transformations and discarded rows to the caller's own event stream."""
        if self.diagnostics is not None:
            self.diagnostics.append(
                {"line": line, "code": code, "field": field, "message": message, **details}
            )

        if self.strict and (code.startswith("INVALID_") or code == "UNKNOWN_REGISTER_TYPE"):
            raise ValueError(f"Line {line}: {message}")

    @staticmethod
    def sanitize_csv_field(val: Any) -> str:
        """
        Sanitizes a CSV field value to prevent CSV Formula Injection (DDE attacks)
        and multiline record desynchronization.

        Rules applied:
            1. Strips non-printable ASCII and surrogate codepoints (U+D800 - U+DFFF).
            2. Replaces internal newlines (\r, \n) with a space to avoid multiline rows.
            3. Detects formula invocation characters (=, +, -, @, |, %, and full-width equivalents).
            4. Safely ignores valid finite numeric literals.
            5. Prepends an apostrophe (') to neutralize formula execution in Excel/LibreOffice.

        Args:
            val: Raw value of any type.

        Returns:
            str: Sanitized, injection-safe string representation.
        """
        if val is None:
            return ""
        if isinstance(val, (int, float)):
            if isinstance(val, float) and not math.isfinite(val):
                return ""
            return str(val)
        s = str(val)
        if not s:
            return ""

        # Fast-path: 99% of normal industrial modbus registers are clean printable ASCII starting with an alnum
        if s.isascii() and s.isprintable() and s[0].isalnum():
            return s

        # Remove control/surrogate characters while normalizing Unicode/ASCII line breaks to space
        def _strip_controls(text: str) -> str:
            text = _UNICODE_LINE_BREAK_RE.sub(" ", text)
            return "".join(
                ch
                for ch in text
                if (ch == "\t" or (ord(ch) >= 32 and not (0x7F <= ord(ch) <= 0x9F)))
                and not (0xD800 <= ord(ch) <= 0xDFFF)
            )

        # Check for leading whitespace or zero-width triggers used in CSV injection payloads
        if s[0] in _CSV_PREFIX_TRIGGERS or s.startswith(_CSV_FULLWIDTH_TRIGGERS):
            return "'" + _strip_controls(s)

        s = _strip_controls(s)
        if not s:
            return ""

        stripped = s.lstrip(_CSV_STRIP_CHARS)
        if not stripped:
            return s

        # Neutralize spreadsheet formula prefix triggers
        if stripped[0] in _CSV_FORMULA_CHARS:
            if stripped in ("%", "%RH"):
                return s
            if "_" in stripped or "inf" in stripped.lower() or "nan" in stripped.lower():
                return "'" + s
            try:
                f = float(stripped)
                if math.isfinite(f):
                    # Negative numbers with leading space can be misinterpreted in some spreadsheet engines
                    if s.startswith(" ") and not s.startswith("  ") and stripped.startswith("-"):
                        return "'" + s
                    return s
            except ValueError:
                pass
            return "'" + s

        return s

    @staticmethod
    def sanitize_unit(value: Any) -> str:
        """Preserve exact engineering symbols only in the unit column."""
        if isinstance(value, str) and value in ("% VRef", "%/min", "%/s"):
            return value
        return Generator.sanitize_csv_field(value)

    @staticmethod
    def normalize_protocol(protocol_str: Any) -> str:
        """
        Normalizes protocol string. ModbusRTU and ModbusTCP are deprecated and consolidated
        into canonical 'Modbus'.
        """
        if protocol_str is None:
            return "Modbus"
        p = str(protocol_str).strip()
        if not p:
            return "Modbus"
        if p.lower() in (
            "modbus",
            "modbusrtu",
            "modbustcp",
            "modbus_rtu",
            "modbus_tcp",
            "modbus rtu",
            "modbus tcp",
            "rtu",
            "tcp",
        ):
            return "Modbus"
        return p

    @staticmethod
    def valid_definition_header(header: list[str]) -> bool:
        """Check the SunPM header layout, accepting documented legacy Modbus aliases."""
        if 2 <= len(header) < 11 and header[0].lower() in {"modbusrtu", "modbustcp"}:
            return not any(header[5:])
        return (
            len(header) == 11
            and bool(header[0].strip())
            and Generator.normalize_protocol(header[0]) == "Modbus"
            and not any(header[5:])
        )

    @staticmethod
    @functools.lru_cache(maxsize=2048)
    def normalize_type(dtype: Any) -> str:
        """
        Normalizes arbitrary manufacturer data type descriptions into WebdynSunPM type codes.

        Handles endianness qualifiers:
            - _WB: Word-swap and Byte-swap (big endian words and bytes)
            - _B: Byte-swap only
            - _W: Word-swap only

        Examples:
            - "uint16" -> "U16"
            - "float32" -> "F32"
            - "float32 big endian" -> "F32_WB"
            - "string 20" -> "STR20"
            - "bitfield16" -> "U16"

        Args:
            dtype: Raw string or object representing the data type.

        Returns:
            str: Normalized WebdynSunPM data type code.
        """
        if not dtype:
            return "U16"
        t = str(dtype).lower().strip()

        # Collapse internal whitespace for fragmented font extractions (e.g. "u1 6" -> "u16")
        compact_t = _COLLAPSE_WHITESPACE_RE.sub("", t)
        if compact_t in ("str", "string"):
            return "STRING"
        # Preserve explicit swap codes for validation, but never infer them from prose.
        if compact_t in ("string_w", "string_b", "string_wb"):
            return compact_t.upper()
        if compact_t in _CANONICAL_TYPE_SET:
            if compact_t.startswith("s"):
                return f"I{compact_t[1:]}".upper()
            return compact_t.upper()

        # Normalize spaces before trailing digits (e.g., "uint 16" -> "uint16")
        for _ in range(2):
            t = _DIGIT_SPLIT_RE.sub(r"\1\2", t)

        # Detect endianness / byte-order suffixes
        suffix = ""
        word_swap = _WORD_SWAP_RE.search(t) is not None
        byte_swap = _BYTE_SWAP_RE.search(t) is not None
        if any(x in t for x in ["_wb", "big endian"]) or (word_swap and byte_swap):
            suffix = "_WB"
        elif byte_swap:
            suffix = "_B"
        elif word_swap:
            suffix = "_W"
        elif "swap" in t:
            suffix = "_WB"
        elif any(x in t for x in ["_b", "big"]):
            suffix = "_B"

        # Direct canonical shorthand matches
        base_shorthand = _SHORTHAND_TYPE_MAP.get(compact_t)
        if base_shorthand:
            return (
                f"{base_shorthand}{suffix}"
                if base_shorthand in _COMMON_VALID_NUMERIC
                else base_shorthand
            )

        # Handle explicit string length notation (e.g. "string 20" -> "STR20", "ASCII (8 bytes)" -> "STR8")
        str_match = _STR_MATCH_RE.search(t)
        if str_match:
            return f"STR{str_match.group(1)}"
        ascii_match = _ASCII_BYTES_RE.search(t)
        if ascii_match:
            return f"STR{ascii_match.group(1)}"

        # Bare "str" maps to STRING; length is typically supplied via quantity column
        if t == "str":
            return "STRING"

        # Bitfield masks (e.g. "Bitfield16") map to unsigned integers of matching width
        clean_bitfield_t = _ADDR_CLEAN_BITFIELD_RE.sub("", t).replace(" ", "")
        bitfield_match = _ADDR_BITFIELD_MATCH_RE.match(clean_bitfield_t)
        if bitfield_match:
            base_bf = f"U{bitfield_match.group(1)}"
            return f"{base_bf}{suffix}" if base_bf in _COMMON_VALID_NUMERIC else base_bf

        # Evaluate pre-compiled synonym patterns
        for pattern, replacement in TYPE_SYNONYMS_COMPILED:
            if pattern.search(t):
                return (
                    f"{replacement}{suffix}"
                    if replacement in _COMMON_VALID_NUMERIC
                    else replacement
                )

        str_pattern_match = _ADDR_STRING_MATCH_RE.match(t)
        if str_pattern_match:
            return f"STR{str_pattern_match.group(1)}"

        if "string" in t:
            return "STRING"

        if t.startswith("str") and t[3:].isdigit():
            return t.upper()

        # Fallback: strip unexpected punctuation and return uppercase
        t = _CLEAN_TYPE_RE.sub("", t)
        return t.upper() if t else "U16"

    @staticmethod
    def is_canonical_type(dtype: str) -> bool:
        """Return True only if *dtype* is a canonical WebdynSunPM type code."""
        if not dtype or not isinstance(dtype, str):
            return False
        dtype_upper = dtype.strip().upper()
        if not dtype_upper:
            return False
        if dtype_upper in _VALID_SPECIAL_TYPES:
            return True
        if RE_TYPE_NUMERIC.match(dtype_upper):
            return True
        str_match = RE_TYPE_STR_CONV.match(dtype_upper)
        if str_match:
            return len(str_match[1]) <= 10 and int(str_match[1]) > 0
        return False

    @staticmethod
    def validate_type(dtype: str) -> bool:
        """
        Validates if a normalized data type string is recognized by WebdynSunPM.

        Args:
            dtype: Normalized type string (e.g. "U16", "STRING", "STR20", "BITS").

        Returns:
            bool: True if the type is valid, False otherwise.
        """
        if not dtype:
            return False
        dtype_upper = str(dtype).strip().upper()
        if not dtype_upper:
            return False
        if dtype_upper in _COMMON_VALID_NUMERIC or dtype_upper in _VALID_SPECIAL_TYPES:
            return True

        # Reject types with no alphanumeric content (e.g. "---", "...")
        if not any(c.isalnum() for c in dtype_upper):
            return False

        # Reject STR0 — zero-length strings are meaningless
        str_conv_match = RE_TYPE_STR_CONV.match(dtype_upper)
        if str_conv_match and (len(str_conv_match[1]) > 10 or int(str_conv_match[1]) <= 0):
            return False

        norm_upper = Generator.normalize_type(dtype_upper)
        return (
            bool(RE_TYPE_NUMERIC.match(dtype_upper))
            or bool(str_conv_match)
            or norm_upper in _COMMON_VALID_NUMERIC
            or norm_upper in _VALID_SPECIAL_TYPES
            or bool(RE_TYPE_NUMERIC.match(norm_upper))
            or bool(RE_TYPE_STR_CONV.match(norm_upper))
        )

    @staticmethod
    def normalize_address_val(addr_part: Any) -> str:
        """
        Converts varied address representations (hexadecimal, range notations, commas)
        into a clean decimal string.

        Supported input formats:
            - Hexadecimal: "0x8232", "8232h", "1F40"
            - Decimal: "40001", "30,001"
            - Range notation: "31657~31658", "0x8232 - 0x82FE" (extracts starting address)

        Args:
            addr_part: Address string or integer.

        Returns:
            str: Normalized base address in decimal string representation.
        """
        if isinstance(addr_part, bool):
            return ""
        if isinstance(addr_part, int):
            return str(addr_part)
        try:
            s = str(addr_part).strip()
        except Exception:
            return ""
        if not s:
            return ""

        # Fast-path: positive decimal integers without range/punctuation (e.g. "40001", "0")
        if s.isdigit() and (s == "0" or not s.startswith("0")):
            return s

        return _normalize_address_cached(s)

    @staticmethod
    def validate_address(address: Any, dtype: str, strict: bool = True) -> bool:
        """
        Validates address syntax and checks Modbus address boundary (0-65535).

        Rules:
            - Non-compound types: single integer ("40001")
            - STRING/RAW: compound address with byte length ("40001_20")
            - BITS: compound address with bit offset and length ("40001_0_16")

        Args:
            address: Address string or int to validate.
            dtype: Associated normalized data type.
            strict: If True, out-of-range addresses (not in 0..65535) fail validation.

        Returns:
            bool: True if the address is valid, False otherwise.
        """
        if address is None:
            return False
        addr_str = str(address).strip()
        dtype_upper = dtype.strip().upper()
        declared_length = RE_TYPE_STR_CONV.match(dtype_upper)
        if declared_length:
            dtype_upper = "STRING"

        if dtype_upper in {"STRING", "RAW"}:
            is_valid_format = RE_ADDR_STRING.match(addr_str) is not None
            if not is_valid_format and not strict and RE_ADDR_INT.match(addr_str) is not None:
                is_valid_format = True
        elif dtype_upper == "BITS":
            is_valid_format = RE_ADDR_BITS.match(addr_str) is not None
        elif dtype_upper.startswith(("U8", "I8")):
            is_valid_format = (
                RE_ADDR_INT.match(addr_str) is not None or RE_ADDR_BYTE.match(addr_str) is not None
            )
        else:
            is_valid_format = RE_ADDR_INT.match(addr_str) is not None

        if not is_valid_format:
            return False

        try:
            parts = addr_str.split("_")
            base_addr_str = Generator.normalize_address_val(parts[0])
            base_addr = int(base_addr_str)
            if base_addr < MIN_MODBUS_ADDRESS:
                logging.warning(
                    f"Address {base_addr} cannot be negative (min: {MIN_MODBUS_ADDRESS})"
                )
                return False
            if base_addr > MAX_MODBUS_ADDRESS:
                logging.warning(
                    f"Address {base_addr} is out of Modbus range ({MIN_MODBUS_ADDRESS}-{MAX_MODBUS_ADDRESS})"
                )
                if strict:
                    return False

            if dtype_upper in {"STRING", "RAW"} and len(parts) > 1:
                str_len = int(parts[1])
                if declared_length and int(declared_length[1]) != str_len:
                    return False
                if str_len <= 0:
                    logging.warning(
                        f"{dtype_upper} address '{address}' must have positive byte length"
                    )
                    return False
                if dtype_upper == "RAW" and str_len % 2:
                    logging.warning(f"RAW address '{address}' byte length must be a multiple of 2")
                    return False

            if dtype_upper == "BITS":
                start_bit = int(parts[1])
                bit_length = int(parts[2])
                if (
                    bit_length <= 0
                    or start_bit < 0
                    or start_bit + bit_length > DEFAULT_BITS_REGISTER_WIDTH
                ):
                    logging.warning(
                        f"BITS address '{address}' must describe a non-empty slice inside bits 0-15"
                    )
                    return False

            end_addr = base_addr + Generator.get_register_count(dtype_upper, addr_str) - 1
            if base_addr <= MAX_MODBUS_ADDRESS < end_addr:
                logging.warning(
                    f"Address span {base_addr}-{end_addr} is out of Modbus range ({MIN_MODBUS_ADDRESS}-{MAX_MODBUS_ADDRESS})"
                )
                if strict:
                    return False
        except (ValueError, IndexError):
            return False

        return True

    @staticmethod
    def get_register_count(dtype: str, address: str) -> int:
        """
        Computes how many 16-bit Modbus registers are occupied by the given data type.

        Width Mapping:
            - U8, I8, U16, I16, BITS: 1 register (16 bits)
            - U32, I32, F32, IP: 2 registers (32 bits)
            - U64, I64, F64: 4 registers (64 bits)
            - MAC: 3 registers (48 bits)
            - IPV6: 8 registers (128 bits)
            - STRING: ceil(byte_length / 2)
            - RAW: byte_length / 2

        Args:
            dtype: Normalized data type.
            address: Address string (provides byte length for STRING types).

        Returns:
            int: Number of 16-bit registers occupied.
        """
        if not dtype or not str(dtype).strip():
            return 1
        raw_upper = str(dtype).strip().upper()
        count = _EXACT_REG_COUNTS.get(raw_upper)
        if count is not None:
            return count
        norm_upper = Generator.normalize_type(raw_upper)
        count = _EXACT_REG_COUNTS.get(norm_upper)
        if count is not None:
            return count
        for check in (raw_upper, norm_upper):
            if RE_COUNT_16_8.match(check):
                return 1
            elif RE_COUNT_32.match(check):
                return 2
            elif RE_COUNT_64.match(check):
                return 4
        if (
            norm_upper in ("STRING", "RAW")
            or norm_upper.startswith("STR")
            or raw_upper in ("STRING", "RAW")
            or raw_upper.startswith("STR")
        ):
            try:
                if "_" in address:
                    str_len = int(address.split("_")[1])
                    if str_len <= 0:
                        return 0
                    return (str_len + 1) // 2
            except (IndexError, ValueError):
                pass
            for check in (norm_upper, raw_upper):
                match_str = RE_TYPE_STR_CONV.match(check)
                if match_str:
                    try:
                        str_len = int(match_str.group(1))
                        if str_len <= 0:
                            return 0
                        return (str_len + 1) // 2
                    except ValueError:
                        pass
            return 0
        return 1

    @staticmethod
    def _parse_numeric(val: Any, default: float = 0.0) -> float:
        """
        Extracts a numeric float value from diverse documentation string formats.

        Handles:
            - Fractions (e.g. "1/100" -> 0.01)
            - Decimal commas (European notation: "0,1" -> 0.1)
            - Thousands separators ("1,000" -> 1000.0)

        Args:
            val: Raw value to parse.
            default: Value returned if parsing fails.

        Returns:
            float: Extracted finite floating point number.
        """
        if val is None or str(val).strip() == "":
            return default
        s = str(val).strip()

        if not s.isascii() or "_" in s:
            return default
        if "," in s:
            # A leading zero is never a thousands group (0,001 means one thousandth).
            if _GROUPED_US_RE.fullmatch(s):
                s = s.replace(",", "")
            elif _GROUPED_EU_RE.fullmatch(s):
                s = s.replace(".", "").replace(",", ".")
            elif "." not in s and "/" not in s:
                s = s.replace(",", ".")
            else:
                return default

        try:
            numerator, slash, denominator = s.partition("/")
            res = float(numerator)
            if slash:
                divisor = float(denominator)
                if divisor == 0 or not math.isfinite(divisor):
                    return default
                res /= divisor
            if not math.isfinite(res) or (
                res == 0 and re.search(r"[1-9]", numerator.lower().partition("e")[0])
            ):
                return default
            return res
        except ValueError:
            return default

    @staticmethod
    def apply_address_offset(
        address: Any,
        offset: int,
        line_num: int | None = None,
        name: str | None = None,
    ) -> str:
        """
        Applies a numeric offset to the base register address while preserving subfield suffixes.

        For example:
            - apply_address_offset("40001", -1) -> "40000"
            - apply_address_offset("40001_20", -1) -> "40000_20"
            - apply_address_offset("40001_0_16", 10) -> "40011_0_16"

        Args:
            address: Raw or formatted address.
            offset: Integer offset to add to the base address.
            line_num: Optional source row number for logging warnings.
            name: Optional register name for logging warnings.

        Returns:
            str: Modified address string with offset applied.
        """
        if address is None or (isinstance(address, str) and not address.strip()):
            return ""
        if isinstance(address, bool):
            return ""
        if offset == 0 and isinstance(address, (int, str)):
            s_addr = str(address).strip()
            if "_" not in s_addr:
                norm = Generator.normalize_address_val(s_addr)
                if norm.isdigit():
                    return norm

        parts = str(address).split("_")
        norm_base = Generator.normalize_address_val(parts[0])
        suffix_parts: list[str] = []
        for part in parts[1:]:
            p_clean = part.strip()
            if p_clean.isascii() and p_clean.isdigit():
                suffix_parts.append(p_clean.lstrip("0") or "0")
            elif re.fullmatch(r"(?:0[xX][0-9A-Fa-f]+|[0-9A-Fa-f]+[hH])", p_clean):
                suffix_parts.append(Generator.normalize_address_val(p_clean))
            else:
                suffix_parts.append(p_clean)
        norm_parts = [norm_base, *suffix_parts]
        try:
            base_addr = int(norm_parts[0]) + offset
            if base_addr < 0:
                msg = f"Address offset {offset} results in negative address {base_addr}"
                if name:
                    msg += f" for '{name}'"
                if line_num:
                    logging.warning(f"Line {line_num}: {msg}")
                else:
                    logging.warning(msg)
            norm_parts[0] = str(base_addr)
        except (ValueError, IndexError):
            pass
        return "_".join(norm_parts)

    def _process_name_and_tag(
        self,
        name: str,
        tag: str,
        line_num: int,
        seen_names: dict[str, int],
        seen_tags: dict[str, int],
        next_suffix: dict[str, int] | None = None,
    ) -> str:
        """
        Generates and deduplicates the Webdyn variable Tag from the register Name.

        WebdynSunPM requires Tags to be unique, lowercase identifiers starting with a letter.

        Args:
            name: Human-readable register name.
            tag: Explicit tag if already provided.
            line_num: Current row number for reporting duplicates.
            seen_names: Dictionary tracking previous name occurrences.
            seen_tags: Dictionary tracking previous tag occurrences.

        Returns:
            str: Normalized unique tag.
        """
        if name:
            if name in seen_names:
                self._record(
                    line_num,
                    "DUPLICATE_NAME",
                    "Name",
                    f"Name first used on line {seen_names[name]}",
                )
                logging.warning(
                    f"Line {line_num}: Duplicate Name '{name}' detected. Previous at line {seen_names[name]}."
                )
            else:
                seen_names[name] = line_num

        if tag in seen_tags:
            self._record(
                line_num, "DUPLICATE_TAG", "Tag", f"Tag first used on line {seen_tags[tag]}"
            )
            logging.warning(
                f"Line {line_num}: Duplicate Tag '{tag}' detected. Previous at line {seen_tags[tag]}."
            )
        if (
            _VALID_IDENTIFIER.fullmatch(tag)
            and tag in seen_tags
            and (self.strict or next_suffix is None)
        ):
            if self.strict:
                raise ValueError(f"Line {line_num}: duplicate explicit tag {tag}")
            return tag
        if next_suffix is None:
            next_suffix = {}
        if not _VALID_IDENTIFIER.fullmatch(tag):
            normalized = unicodedata.normalize("NFKD", tag or name)
            ascii_name = "".join(ch for ch in normalized if not unicodedata.combining(ch))
            base_tag = _TAG_BASE_RE.sub("", ascii_name.lower().replace(" ", "_"))
            base_tag = _MULTI_UNDERSCORE_RE.sub("_", base_tag).strip("_")
            if not base_tag or not base_tag[0].isalpha():
                base_tag = f"v_{base_tag}" if base_tag else "var"
            tag = base_tag
        if tag in seen_tags:
            base_tag = tag
            # At most len(seen_tags) existing suffixes can collide, even when supplied explicitly.
            for counter in range(next_suffix.get(base_tag, 1), len(seen_tags) + 2):
                tag = f"{base_tag}_{counter}"
                if tag not in seen_tags:
                    next_suffix[base_tag] = counter + 1
                    break
        seen_tags[tag] = line_num
        return tag

    def _determine_info1(self, reg_type_str: str, line_num: int = 0) -> str:
        """
        Maps a register type string to the Webdyn Info1 Modbus function code.

        Returns:
            - "1": Coil (0x)
            - "2": Discrete Input (1x)
            - "3": Holding Register (4x) [Default]
            - "4": Input Register (3x)
        """
        if reg_type_str is None:
            return MODBUS_HOLDING
        lt = str(reg_type_str).lower().strip()
        if not lt:
            return MODBUS_HOLDING
        if re.fullmatch(r"fc\d{3,}", lt) and line_num:
            self._record(
                line_num, "UNKNOWN_REGISTER_TYPE", "RegisterType", "Malformed function code"
            )
            return MODBUS_HOLDING
        if lt in self.register_type_map:
            return self.register_type_map[lt]
        elif lt in MODBUS_VALID_INFO1:
            return lt

        # Substring / pattern matching for complex banners or embedded function code descriptions
        if "0x02" in lt or "discrete" in lt or "fc02" in lt:
            return MODBUS_DISCRETE
        if "0x04" in lt or "input register" in lt or "read input" in lt or "fc04" in lt:
            return MODBUS_INPUT
        if "0x01" in lt or "coil" in lt or "fc01" in lt:
            return MODBUS_COIL
        if (
            "0x03" in lt
            or "0x16" in lt
            or "0x10" in lt
            or "0x06" in lt
            or "holding" in lt
            or "read holding" in lt
            or "fc03" in lt
            or "fc16" in lt
            or "fc10" in lt
            or "fc06" in lt
            or lt in ("register", "registre", "reg")
        ):
            return MODBUS_HOLDING

        if line_num:
            self._record(
                line_num,
                "UNKNOWN_REGISTER_TYPE",
                "RegisterType",
                f"Unknown register type {reg_type_str!r}, using holding register",
            )
            logging.warning(
                f"Line {line_num}: Unknown RegisterType '{reg_type_str}'. Defaulting to {MODBUS_HOLDING}."
            )
        return MODBUS_HOLDING

    @staticmethod
    def _bit_slice(address: str, dtype: str) -> tuple[int, int] | None:
        """
        Extracts the (bit_start, bit_end) range for BITS and byte-addressed (U8/I8) data types within a 16-bit register.

        Returns:
            tuple[int, int] | None: Inclusive (start_bit, end_bit) slice, or None if not subword.
        """
        dtype_u = dtype.strip().upper()
        addr_clean = address.strip()
        if dtype_u == "BITS":
            try:
                _, start, length = addr_clean.split("_")
                bit_start = int(start)
                return bit_start, bit_start + int(length) - 1
            except (ValueError, IndexError):
                return None
        if dtype_u.startswith(("U8", "I8")) and "_" in addr_clean:
            try:
                _, byte_idx = addr_clean.split("_")
                b = int(byte_idx)
                if b == 0:
                    return 0, 7
                elif b == 1:
                    return 8, 15
            except (ValueError, IndexError):
                return None
        return None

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
    ) -> bool:
        """
        Checks for address collisions across registers using an interval binary search (O(log N)).

        Supports both modern RegisterEntry dataclass objects and legacy positional arguments.

        Collision Rules:
            - Two registers overlap if they share the same Info1 (Modbus address space)
              and their numerical address ranges [start, start + length - 1] intersect.
            - Exception: Multiple BITS or byte-addressed (U8/I8) entries packed into the same
              16-bit word do NOT conflict if their bit slices [bit_start, bit_end] are disjoint.

        Args:
            info1: Info1 function code string or a RegisterEntry instance.
            address: Address string (ignored if info1 is a RegisterEntry).
            dtype: Data type string.
            name: Register variable name.
            line_num: Current line number.
            address_usage: State dictionary storing sorted intervals per Info1 space.
            warned_lines: Set tracking reported collision line pairs to prevent duplicate warnings.

        Returns:
            bool: True if an address overlap is detected, False otherwise.
        """
        if isinstance(info1, RegisterEntry):
            entry = info1
            if isinstance(address, dict):
                address_usage = address
            if isinstance(dtype, set):
                warned_lines = dtype
            info1_val = str(entry.info1).strip()
            address_val = str(entry.address).strip()
            dtype_val = str(entry.dtype).strip()
            name_val = entry.name
            line_num_val = entry.line_num
        else:
            info1_val = str(info1).strip()
            address_val = str(address).strip() if address is not None else ""
            dtype_val = str(dtype).strip()
            name_val = str(name)
            line_num_val = int(line_num)

        if address_usage is None:
            address_usage = {}
        if warned_lines is None:
            warned_lines = set()

        try:
            addr_part = address_val.split("_")[0]
            start_addr = int(self.normalize_address_val(addr_part))
            reg_count = self.get_register_count(dtype_val, address_val)
            end_addr = start_addr + reg_count - 1

            if info1_val not in address_usage:
                address_usage[info1_val] = {"intervals": [], "max_len": 0}

            usage = address_usage[info1_val]
            intervals = usage["intervals"]
            max_len = usage["max_len"]

            is_bits = dtype_val.upper() == "BITS"
            is_subword = is_bits or dtype_val.upper().startswith(("U8", "I8"))
            current_bits = self._bit_slice(address_val, dtype_val)
            overlap_detected = False

            # Binary search for interval insertion position
            idx = bisect.bisect_left(intervals, (start_addr, -1, -1, "", "", -1, -1))

            def slices_overlap(u_type: str, u_start: int, u_bit_start: int, u_bit_end: int) -> bool:
                """Checks if two entries in the same word have overlapping bit slices."""
                u_is_subword = u_type == "BITS" or u_type.startswith(("U8", "I8"))
                if not (is_subword and u_is_subword and start_addr == u_start):
                    return True
                if current_bits is None or u_bit_start < 0 or u_bit_end < 0:
                    return True
                bit_start, bit_end = current_bits
                return max(bit_start, u_bit_start) <= min(bit_end, u_bit_end)

            # Retain one conflicting witness per row. Keeping every pair makes
            # repeated addresses consume quadratic memory and log volume.
            for j in range(idx, len(intervals)):
                u_start, u_end, u_line, u_name, u_type, u_bit_start, u_bit_end = intervals[j]
                if u_start > end_addr:
                    break
                if max(start_addr, u_start) <= min(end_addr, u_end):
                    if not slices_overlap(u_type, u_start, u_bit_start, u_bit_end):
                        continue
                    overlap_detected = True
                    warn_key = (
                        (line_num_val, u_line) if line_num_val <= u_line else (u_line, line_num_val)
                    )
                    if warn_key not in warned_lines:
                        if log_warnings:
                            logging.warning(
                                f"Line {line_num_val}: Address overlap detected for '{name_val}' at {max(start_addr, u_start)}. Overlaps with '{u_name}' (Line {u_line})."
                            )
                        warned_lines.add(warn_key)
                    break

            # Scan backward intervals within maximum span
            for j in range(-1 if overlap_detected else idx - 1, -1, -1):
                u_start, u_end, u_line, u_name, u_type, u_bit_start, u_bit_end = intervals[j]
                if start_addr - u_start > max_len:
                    break
                if max(start_addr, u_start) <= min(end_addr, u_end):
                    if not slices_overlap(u_type, u_start, u_bit_start, u_bit_end):
                        continue
                    overlap_detected = True
                    warn_key = (
                        (line_num_val, u_line) if line_num_val <= u_line else (u_line, line_num_val)
                    )
                    if warn_key not in warned_lines:
                        if log_warnings:
                            logging.warning(
                                f"Line {line_num_val}: Address overlap detected for '{name_val}' at {max(start_addr, u_start)}. Overlaps with '{u_name}' (Line {u_line})."
                            )
                        warned_lines.add(warn_key)
                    break

            bit_start, bit_end = current_bits if current_bits is not None else (-1, -1)
            bisect.insort(
                intervals,
                (
                    start_addr,
                    end_addr,
                    line_num_val,
                    name_val,
                    dtype_val.upper(),
                    bit_start,
                    bit_end,
                ),
            )
            if reg_count > max_len:
                usage["max_len"] = reg_count

            return overlap_detected
        except (ValueError, IndexError):
            return False

    @staticmethod
    def _calculate_coefficients(
        factor_str: Any, offset_str: Any, scale_factor_str: Any, *, reject_invalid: bool = False
    ) -> tuple[str, str]:
        """
        Calculates Webdyn linear scaling coefficients (CoefA and CoefB).

        The WebdynSunPM data logging engine applies the polynomial conversion:
            Physical Value = CoefA * Raw_Value + CoefB

        Calculation:
            CoefA = Factor * (10 ^ ScaleFactor)
            CoefB = Offset

        Returns:
            tuple[str, str]: (CoefA, CoefB) formatted to 6 decimal places.
        """
        factor = Generator._parse_numeric(
            factor_str, default=math.nan if reject_invalid and factor_str else 1.0
        )
        offset = Generator._parse_numeric(
            offset_str, default=math.nan if reject_invalid and offset_str else 0.0
        )
        if reject_invalid and not (math.isfinite(factor) and math.isfinite(offset)):
            raise ValueError("Non-finite or invalid scaling coefficient")
        try:
            exponent = Generator._parse_numeric(scale_factor_str or 0, default=math.nan)
            scale_val = int(exponent)
            if abs(scale_val) > 100 or (reject_invalid and not float(exponent).is_integer()):
                raise ValueError("ScaleFactor must be an integer in -100..100")
        except (ValueError, OverflowError) as exc:
            if reject_invalid:
                raise ValueError("Invalid scale exponent") from exc
            scale_val = 0

        try:
            val_a = factor * (10**scale_val)
            if reject_invalid and (not math.isfinite(val_a) or (val_a == 0 and factor != 0)):
                raise ValueError("Scaling coefficient out of range")
            coef_a = "1.000000" if not math.isfinite(val_a) else f"{val_a:.6f}"
            if val_a and float(coef_a) == 0:
                coef_a = str(val_a)
        except (OverflowError, ValueError):
            if reject_invalid:
                raise
            coef_a = "1.000000"

        try:
            coef_b = "0.000000" if not math.isfinite(offset) else f"{offset:.6f}"
            if offset and math.isfinite(offset) and float(coef_b) == 0:
                coef_b = str(offset)
        except (OverflowError, ValueError):
            coef_b = "0.000000"

        return coef_a, coef_b

    def process_rows(
        self, rows: Iterable[dict[str, Any]], address_offset: int = 0
    ) -> Iterator[dict[str, Any]]:
        """
        Streams and normalizes raw register records into validated WebdynSunPM dictionary rows.

        Args:
            rows: Iterable stream of extracted register dictionaries.
            address_offset: Global numerical offset to shift all register addresses.

        Yields:
            dict[str, Any]: Standardized Webdyn register row dictionary containing:
                - Info1: Modbus register type code ("1", "2", "3", "4")
                - Info2: Modbus address string
                - Info3: Normalized Webdyn type
                - Info4: Reserved field (empty string)
                - Name: Human-readable variable description
                - Tag: Normalized unique variable identifier
                - CoefA: Scaling multiplier factor
                - CoefB: Scaling offset bias
                - Unit: Engineering measurement unit
                - Action: Access code ("1"=Write/RW, "4"=Read-only)
        """
        seen_names: dict[str, int] = {}
        seen_tags: dict[str, int] = {}
        next_suffix: dict[str, int] = {}
        address_usage: dict[str, dict[str, Any]] = {}
        warned_lines: set[tuple[int, int]] = set()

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
            # Callers may pass back complete rows emitted by process_rows().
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

            original = address
            address = Generator.apply_address_offset(address, address_offset, line_num, name)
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
            if dtype == "STRING" and "_" in address:
                address = _TRAILING_NON_DIGIT_RE.sub("", address)

            if not self.validate_address(address, dtype):
                self._record(
                    line_num, "INVALID_ADDRESS", "Address", f"Skipped invalid address {address!r}"
                )
                logging.warning(
                    f"Line {line_num}: Invalid Address '{address}' for Type '{dtype}'. Skipping."
                )
                continue

            try:
                coef_a, coef_b = self._calculate_coefficients(
                    factor, offset, scale_factor_str, reject_invalid=True
                )
            except ValueError as exc:
                self._record(line_num, "INVALID_SCALING", "Factor", str(exc))
                logging.warning("Line %s: Skipping row: %s", line_num, exc)
                continue
            # Validate explicit access before inferring an action from a tag.
            # A CMD_* label cannot promote a read-only or malformed input to a write.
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
            tag = self._process_name_and_tag(
                name, tag, line_num, seen_names, seen_tags, next_suffix
            )
            info1 = self._determine_info1(reg_type_str, line_num)
            if self._check_address_overlap(
                info1, address, dtype, name, line_num, address_usage, warned_lines
            ):
                self._record(
                    line_num,
                    "ADDRESS_OVERLAP",
                    "Address",
                    f"Address {address} overlaps an earlier entry in FC{info1}",
                )

            # Action normalization with intelligent defaulting:
            # Inputs and Discrete Inputs default to Read-Only ("4"), Coils/Holding default to Write/RW ("1").
            # Official supervisory control commands (CMD_*) must always have Action 1 (Write/RW).
            if action == "0":
                norm_action = "0"
            elif tag.startswith("ALARM_") or tag in ("FAULT_CODE", "ALARM"):
                norm_action = "9"
            else:
                if not act_str:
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
                            "défaut",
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
            yield processed

    def _validate_row_info1(
        self,
        info1: Any,
        line_num: int,
        strict: bool,
        issues: list[ValidationIssue],
        type_counts: dict[str, int],
    ) -> tuple[str, bool]:
        """Validates the Info1 Modbus function code field."""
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

    def _validate_row_tag(
        self,
        tag: Any,
        line_num: int,
        seen_tags: dict[str, int],
        issues: list[ValidationIssue],
    ) -> bool:
        """Validates variable Tag uniqueness."""
        if tag:
            if tag in seen_tags:
                msg = f"Line {line_num}: Fatal Error - Duplicate Tag '{tag}' (previously at line {seen_tags[tag]})."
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
            seen_tags[tag] = line_num
        return True

    def _validate_row_type(
        self,
        info3: Any,
        line_num: int,
        issues: list[ValidationIssue],
        strict: bool = True,
    ) -> bool:
        """Validates the Webdyn SunPM data type."""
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
        type_valid = self.is_canonical_type(info3_str) if strict else self.validate_type(info3_str)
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

    def _validate_row_address(
        self,
        info2: Any,
        info3: Any,
        line_num: int,
        strict: bool,
        issues: list[ValidationIssue],
    ) -> bool:
        """Validates register address format and boundary range."""
        if not self.validate_address(info2, info3, strict=strict):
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

    def _validate_row_action(
        self,
        action_val: str,
        line_num: int,
        strict: bool,
        issues: list[ValidationIssue],
        *,
        tag: str = "",
    ) -> bool:
        """Validates the Action access permission code."""
        if ((strict or action_val) and action_val not in self.allowed_actions) or (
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

    def _validate_row_coefs(
        self,
        row: list[str],
        line_num: int,
        strict: bool,
        issues: list[ValidationIssue],
    ) -> bool:
        """Validates CoefA and CoefB finite float values."""
        valid = True
        for coef_idx, coef_name in ((7, "CoefA"), (8, "CoefB")):
            c_val = str(row[coef_idx]).strip()
            if not c_val and not strict:
                continue
            if (
                "," in c_val
                or "/" in c_val
                or not math.isfinite(self._parse_numeric(c_val, default=math.nan))
            ):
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
        return valid

    def _validate_csv_stream(
        self,
        stream: IO[str],
        *,
        strict: bool = False,
        strict_overlap: bool = False,
        check_overlap: bool = True,
        filename: str = "",
    ) -> ValidationReport:
        """Core validation routine shared by file-based and in-memory CSV validators."""
        valid = True
        issues: list[ValidationIssue] = []
        seen_tags: dict[str, int] = {}
        address_usage: dict[str, dict[str, Any]] = {}
        warned_lines: set[tuple[int, int]] = set()
        type_counts: dict[str, int] = {}
        total_registers = 0

        try:
            reader = csv.reader(stream, delimiter=";", strict=strict)
            header = next(reader, None)
            if (
                not header
                or len(header) < 2
                or not any(header)
                or (strict and not self.valid_definition_header(header))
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
                # Webdyn format: Index;Info1;Info2;Info3;Info4;Name;Tag;CoefA;CoefB;Unit;Action
                info1, info2, info3, name, tag = (
                    row[1],
                    row[2],
                    row[3],
                    row[5],
                    row[6],
                )

                info1_str, is_info1_valid = self._validate_row_info1(
                    info1, line_num, strict, issues, type_counts
                )
                if not is_info1_valid:
                    valid = False

                if not self._validate_row_tag(tag, line_num, seen_tags, issues):
                    valid = False

                if not self._validate_row_type(info3, line_num, issues, strict=strict):
                    valid = False

                if not self._validate_row_address(info2, info3, line_num, strict, issues):
                    valid = False

                action_val = str(row[10]).strip()
                if not self._validate_row_action(action_val, line_num, strict, issues, tag=tag):
                    valid = False

                if not self._validate_row_coefs(row, line_num, strict, issues):
                    valid = False

                if check_overlap:
                    prev_warned = len(warned_lines)
                    self._check_address_overlap(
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
            stats = {
                "errors": err_count,
                "warnings": warn_count,
                "types": type_counts,
                "registers": total_registers,
            }
            return ValidationReport(
                is_valid=valid,
                register_count=total_registers,
                issues=issues,
                stats=stats,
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
        self,
        text: str,
        filename: str = "",
        strict: bool = False,
        strict_overlap: bool = False,
        *,
        check_overlap: bool = True,
    ) -> ValidationReport:
        """Validate in-memory WebdynSunPM definition CSV text without disk I/O."""
        return self._validate_csv_stream(
            io.StringIO(text, newline=""),
            strict=strict,
            strict_overlap=strict_overlap,
            check_overlap=check_overlap,
            filename=filename,
        )

    def validate_csv_detailed(
        self,
        filepath: str,
        strict: bool = False,
        strict_overlap: bool | None = None,
        *,
        check_overlap: bool = True,
    ) -> ValidationReport:
        """
        Validates an existing WebdynSunPM definition CSV file and returns a detailed report.

        Checks:
            - UTF-8-sig / UTF-16 encoding with valid semicolon-separated columns.
            - Header format with protocol and manufacturer fields.
            - Minimum column count (11 columns).
            - Valid Info1 Modbus function codes (1, 2, 3, 4).
            - Fatal uniqueness check for variable Tags.
            - Supported Webdyn data types.
            - Address syntax and 0..65535 boundary compliance.
            - Finite numeric CoefA and CoefB values.
            - Address interval collision detection.

        Args:
            filepath: Path to the definition CSV file.
            strict: If True, treat all warnings as validation errors.
            strict_overlap: If True, address overlaps fail validation. Defaults to strict.

        Returns:
            ValidationReport: Summary report containing boolean validity, issue counts, and register statistics.
        """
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
            with open(filepath, "rb") as f:
                header_bytes = f.read(4)
                if header_bytes.startswith((b"\xff\xfe", b"\xfe\xff")):
                    if strict:
                        msg = f"UTF-16 BOM is prohibited in strict mode: {filepath}"
                        logging.error(msg)
                        return ValidationReport(
                            is_valid=False,
                            register_count=0,
                            issues=[
                                ValidationIssue(
                                    line=0,
                                    severity="ERROR",
                                    code="IO_ERROR",
                                    field="encoding",
                                    message=msg,
                                )
                            ],
                            stats={"errors": 1, "warnings": 0, "types": {}, "registers": 0},
                        )
                    encoding = "utf-16"
                elif header_bytes.startswith(b"\xef\xbb\xbf"):
                    if strict:
                        msg = f"UTF-8 BOM is prohibited in strict mode: {filepath}"
                        logging.error(msg)
                        return ValidationReport(
                            is_valid=False,
                            register_count=0,
                            issues=[
                                ValidationIssue(
                                    line=0,
                                    severity="ERROR",
                                    code="IO_ERROR",
                                    field="encoding",
                                    message=msg,
                                )
                            ],
                            stats={"errors": 1, "warnings": 0, "types": {}, "registers": 0},
                        )
                    encoding = "utf-8-sig"
                elif strict:
                    encoding = "utf-8"
                else:
                    raw_data = header_bytes + f.read()
                    try:
                        raw_data.decode("utf-8")
                        encoding = "utf-8"
                    except UnicodeDecodeError:
                        try:
                            raw_data.decode("utf-8-sig")
                            encoding = "utf-8-sig"
                        except UnicodeDecodeError:
                            try:
                                raw_data.decode("windows-1252")
                                encoding = "windows-1252"
                            except UnicodeDecodeError:
                                encoding = "utf-8"

            with open(filepath, encoding=encoding, newline="") as f:
                return self._validate_csv_stream(
                    f,
                    strict=strict,
                    strict_overlap=strict_overlap,
                    check_overlap=check_overlap,
                    filename=filepath,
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

    def validate_csv(
        self,
        filepath: str,
        strict: bool = False,
        strict_overlap: bool | None = None,
    ) -> bool:
        """
        Validates an existing WebdynSunPM definition file and returns True if valid.

        Args:
            filepath: Path to definition CSV file.
            strict: If True, warnings are treated as fatal.
            strict_overlap: If True, address overlaps cause failure.

        Returns:
            bool: True if the file passed validation, False otherwise.
        """
        report = self.validate_csv_detailed(filepath, strict=strict, strict_overlap=strict_overlap)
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
        """
        Writes WebdynSunPM definition CSV output atomically with formula injection sanitization.

        When output is a string filepath, the file is written to a temporary sibling file
        in the target directory, synced to disk via os.fsync, and atomically replaced into place.

        Args:
            output: Filepath string, open file object, or None (defaults to sys.stdout).
            processed_rows: Stream of normalized register dictionaries.
            config: Header configuration object or manufacturer string for legacy positional callers.
            *args: Optional legacy positional parameters (model, protocol, category, forced_write).
            validation_strict: When configured, validate the complete staged definition
                before replacing a file or copying text to a caller-owned stream.
                None skips validation and writes streams directly.
            **kwargs: Optional keyword parameters for header metadata.

        Returns:
            bool: True after successful output; False on write or validation failure.
        """
        if isinstance(config, (CSVHeaderConfig, GeneratorConfig)):
            mfg_val = getattr(config, "manufacturer", "") or ""
            model_val = getattr(config, "model", "") or ""
            protocol_val = getattr(config, "protocol", "Modbus") or "Modbus"
            category_val = getattr(config, "category", "Inverter") or "Inverter"
            forced_write_val = getattr(config, "forced_write", "") or ""
        elif isinstance(config, str):
            mfg_val = config
            model_val = str(args[0]) if args else str(kwargs.get("model", ""))
            protocol_val = (
                str(args[1]) if len(args) > 1 else str(kwargs.get("protocol", "Modbus"))
            ) or "Modbus"
            category_val = (
                str(args[2]) if len(args) > 2 else str(kwargs.get("category", "Inverter"))
            ) or "Inverter"
            forced_write_val = (
                str(args[3]) if len(args) > 3 else str(kwargs.get("forced_write", ""))
            ) or ""
        else:
            mfg_val = str(kwargs.get("manufacturer", "")) or ""
            model_val = str(kwargs.get("model", "")) or ""
            protocol_val = str(kwargs.get("protocol", "Modbus")) or "Modbus"
            category_val = str(kwargs.get("category", "Inverter")) or "Inverter"
            forced_write_val = str(kwargs.get("forced_write", "")) or ""

        protocol_val = Generator.normalize_protocol(protocol_val)

        encoding_val = (
            getattr(config, "encoding", "utf-8")
            if isinstance(config, (CSVHeaderConfig, GeneratorConfig))
            else str(kwargs.get("encoding", "utf-8"))
        ) or "utf-8"

        type_counts = {"1": 0, "2": 0, "3": 0, "4": 0}
        type_labels = {
            "1": "Coils",
            "2": "Discrete",
            "3": "Holding",
            "4": "Input",
        }
        is_path_output = isinstance(output, (str, os.PathLike))
        if isinstance(output, str):
            output_path_str: str | None = output
        elif isinstance(output, os.PathLike):
            output_path_str = os.fsdecode(os.fspath(output))
        else:
            output_path_str = None

        outfile: Any = None
        temp_path: str | None = None
        stream_staging = not is_path_output and validation_strict is not None
        owns_output = is_path_output or stream_staging
        target_stream: Any = sys.stdout if output is None else output

        try:
            if is_path_output:
                assert output_path_str is not None
                target_path = os.path.abspath(output_path_str)
                target_dir = os.path.dirname(target_path)
                fd, temp_path = tempfile.mkstemp(
                    prefix=f".{os.path.basename(target_path)}.",
                    suffix=".tmp",
                    dir=target_dir or None,
                )
                outfile = os.fdopen(fd, "w", newline="", encoding=encoding_val)
            elif stream_staging:
                outfile = tempfile.NamedTemporaryFile(
                    mode="w", newline="", encoding=encoding_val, delete=False
                )
                temp_path = outfile.name
            elif output is None:
                outfile = sys.stdout
            else:
                outfile = output

            writer = csv.writer(outfile, delimiter=";", lineterminator="\r\n")

            header_row = [
                Generator.sanitize_csv_field(protocol_val),
                Generator.sanitize_csv_field(category_val),
                Generator.sanitize_csv_field(mfg_val),
                Generator.sanitize_csv_field(model_val),
                Generator.sanitize_csv_field(forced_write_val),
                "",
                "",
                "",
                "",
                "",
                "",
            ]
            writer.writerow(header_row)

            total = 0
            for index, row in enumerate(processed_rows, start=1):
                writer.writerow(
                    [
                        str(index),
                        Generator.sanitize_csv_field(row["Info1"]),
                        Generator.sanitize_csv_field(row["Info2"]),
                        Generator.sanitize_csv_field(row["Info3"]),
                        Generator.sanitize_csv_field(row["Info4"]),
                        Generator.sanitize_csv_field(row["Name"]),
                        Generator.sanitize_csv_field(row["Tag"]),
                        Generator.sanitize_csv_field(row["CoefA"]),
                        Generator.sanitize_csv_field(row["CoefB"]),
                        Generator.sanitize_unit(row["Unit"]),
                        Generator.sanitize_csv_field(row["Action"]),
                    ]
                )
                info1_key = str(row["Info1"])
                type_counts[info1_key] = type_counts.get(info1_key, 0) + 1
                total += 1

            if owns_output:
                if validation_strict is not None and total == 0:
                    logging.error("No valid registers generated; destination preserved.")
                    return False
                outfile.flush()
                os.fsync(outfile.fileno())
                outfile.close()
                outfile = None
                if temp_path is not None:
                    if validation_strict is not None and not Generator().validate_csv(
                        temp_path, strict=validation_strict
                    ):
                        logging.error("Output definition failed validation; destination preserved.")
                        return False
                    if is_path_output:
                        assert output_path_str is not None
                        _atomic_replace(temp_path, os.path.abspath(output_path_str))
                        temp_path = None
                        from DefFileGenerator.versioning import sync_versioning_for_output

                        sync_versioning_for_output(output_path_str)
                    else:
                        with open(temp_path, encoding=encoding_val, newline="") as staged:
                            while chunk := staged.read(65536):
                                if target_stream.write(chunk) != len(chunk):
                                    raise OSError("Incomplete definition stream write")

            summary = ", ".join(
                [f"{type_labels.get(str(k), str(k))}: {v}" for k, v in type_counts.items() if v > 0]
            )
            if summary:
                logging.info(f"Generated {total} registers ({summary})")
            return True
        except Exception as e:
            if not stream_staging and not isinstance(e, (OSError, csv.Error)):
                raise
            logging.error(f"Error writing output CSV: {e}")
            return False
        finally:
            if owns_output and outfile is not None:
                with suppress(OSError):
                    outfile.close()
            if temp_path is not None:
                with suppress(OSError):
                    os.unlink(temp_path)


# -----------------------------------------------------------------------------
# Template Generation & Top-Level Execution
# -----------------------------------------------------------------------------


def generate_template(output_file: str | None, mode: str = "input") -> bool:
    """
    Generates a sample template CSV file.

    Modes:
        - "input": Generates a simplified, human-friendly register map CSV.
        - "definition": Generates a valid raw WebdynSunPM semicolon-delimited CSV.

    Args:
        output_file: Destination in an existing directory, or None for standard output.
        mode: "input" or "definition".

    Returns:
        bool: True after successful output; False on a write failure.
    """
    if mode == "definition":
        headers = [
            "Modbus",
            "Inverter",
            "SampleManufacturer",
            "SampleModel",
            "",
            "",
            "",
            "",
            "",
            "",
            "",
        ]
        rows = [
            [
                "1",
                "3",
                "40001",
                "U16",
                "",
                "Active Power",
                "active_power",
                "1.000000",
                "0.000000",
                "W",
                "4",
            ],
            [
                "2",
                "3",
                "40002",
                "U16",
                "",
                "Voltage",
                "voltage",
                "0.100000",
                "0.000000",
                "V",
                "4",
            ],
        ]
        delimiter = ";"
    else:
        headers = [
            "Name",
            "Tag",
            "RegisterType",
            "Address",
            "Type",
            "Factor",
            "Offset",
            "Unit",
            "Action",
            "ScaleFactor",
        ]
        rows = [
            [
                "Example Variable",
                "example_tag",
                "Holding Register",
                "30001",
                "U16",
                "1",
                "0",
                "V",
                "4",
                "0",
            ],
            [
                "Convenience String",
                "str_tag",
                "Holding Register",
                "30030",
                "STR20",
                "",
                "",
                "",
                "4",
                "",
            ],
        ]
        delimiter = ","

    try:
        if output_file:
            parent = os.path.dirname(os.path.abspath(output_file))
            if not os.path.isdir(parent):
                raise NotADirectoryError(f"Template output directory unavailable: {parent}")
        encoding = "utf-8"
        output_context = (
            staged_text_output(output_file, encoding=encoding)
            if output_file
            else nullcontext(sys.stdout)
        )
        with output_context as outfile:
            writer = csv.writer(outfile, delimiter=delimiter, lineterminator="\r\n")
            writer.writerow(headers)
            writer.writerows(rows)
        return True
    except (OSError, csv.Error) as e:
        logging.error(f"Error generating template: {e}")
        return False


def run_generator(
    config: GeneratorConfig,
    input_data: Iterable[dict[str, Any]] | None = None,
) -> bool:
    """
    Executes definition generation from a GeneratorConfig object and optional input stream.

    Args:
        config: Execution configuration.
        input_data: Optional pre-extracted register stream. If None, reads from config.input_file.

    Returns:
        bool: True after successful generation; False on input, output, or validation failure.
    """
    if config.input_file and config.output:
        ledger = version_ledger_path(config.output)
        if paths_refer_to_same_file(config.input_file, config.output) or (
            ledger is not None and paths_refer_to_same_file(config.input_file, str(ledger))
        ):
            logging.error("The output file and version ledger must differ from the source file.")
            return False

    generator = Generator(strict=config.strict_validation is True, diagnostics=config.diagnostics)
    if type(config.address_offset) is not int or abs(config.address_offset) > 65535:
        if config.diagnostics is not None:
            config.diagnostics.append(
                dict(
                    line=0,
                    code="INVALID_OFFSET",
                    field="Address",
                    message="Expected an integer in -65535..65535",
                )
            )
        logging.error("Invalid address offset")
        return False
    if config.template:
        mode = config.template_mode
        if input_data is not None:
            mode = "definition"
        return generate_template(config.output, mode=mode)

    manufacturer = config.manufacturer or "Manufacturer"
    model = config.model or "Model"

    if input_data is None:
        if not config.input_file:
            logging.error("input_file or input_data is required.")
            return False
        if not os.path.exists(config.input_file):
            logging.error(f"Input file not found: {config.input_file}")
            return False

    try:
        hdr_cfg = CSVHeaderConfig(
            manufacturer=manufacturer,
            model=model,
            protocol=config.protocol,
            category=config.category,
            encoding=config.encoding,
            forced_write=config.forced_write,
        )
        if input_data is not None:
            processed_rows = generator.process_rows(input_data, config.address_offset)
            return generator.write_output_csv(
                config.output,
                processed_rows,
                hdr_cfg,
                validation_strict=generator.strict,
            )
        else:
            if not config.input_file:
                logging.error("input_file or input_data is required.")
                return False
            if not os.path.exists(config.input_file):
                logging.error(f"Input file not found: {config.input_file}")
                return False
            if os.path.getsize(config.input_file) > MAX_DOCUMENT_INPUT_BYTES:
                logging.error(
                    f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes."
                )
                return False
            encoding = "utf-8-sig"
            total_bytes = 0
            with open(config.input_file, mode="rb") as f:
                first_chunk = f.read(65536)
                total_bytes += len(first_chunk)
                if total_bytes > MAX_DOCUMENT_INPUT_BYTES:
                    logging.error(
                        f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes."
                    )
                    return False
                if first_chunk.startswith((b"\xff\xfe", b"\xfe\xff")):
                    encoding = "utf-16"
                    chunk = first_chunk
                    while chunk:
                        chunk = f.read(65536)
                        total_bytes += len(chunk)
                        if total_bytes > MAX_DOCUMENT_INPUT_BYTES:
                            logging.error(
                                f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes."
                            )
                            return False
                else:
                    if b"\x00" in first_chunk:
                        logging.error("Input CSV contains prohibited NUL bytes.")
                        return False
                    decoder = codecs.getincrementaldecoder("utf-8-sig")(errors="strict")
                    try:
                        chunk = first_chunk
                        while chunk:
                            decoder.decode(chunk, final=False)
                            chunk = f.read(65536)
                            total_bytes += len(chunk)
                            if total_bytes > MAX_DOCUMENT_INPUT_BYTES:
                                logging.error(
                                    f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes."
                                )
                                return False
                            if b"\x00" in chunk:
                                logging.error("Input CSV contains prohibited NUL bytes.")
                                return False
                        decoder.decode(b"", final=True)
                    except UnicodeDecodeError:
                        encoding = "windows-1252"
                        while chunk := f.read(65536):
                            total_bytes += len(chunk)
                            if total_bytes > MAX_DOCUMENT_INPUT_BYTES:
                                logging.error(
                                    f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes."
                                )
                                return False
                            if b"\x00" in chunk:
                                logging.error("Input CSV contains prohibited NUL bytes.")
                                return False

            with open(config.input_file, encoding=encoding, newline="") as csvfile:
                snippet = csvfile.read(2048)
                csvfile.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(snippet, delimiters=";,")
                except csv.Error:
                    dialect = csv.excel
                reader = csv.DictReader(csvfile, dialect=dialect)
                processed_rows = generator.process_rows(reader, config.address_offset)

                return generator.write_output_csv(
                    config.output,
                    processed_rows,
                    hdr_cfg,
                    validation_strict=generator.strict,
                )
    except Exception as e:
        logging.error(f"An error occurred during generation: {e}")
        return False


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


if __name__ == "__main__":
    main()
