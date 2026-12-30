"""Core Modbus & WebdynSunPM domain constants, regexes, and data models."""

from __future__ import annotations

import functools
import itertools
import re
from collections.abc import Iterable, Iterator
from dataclasses import dataclass, field
from typing import Any

# WebdynSunPM Modbus Info1 Function Codes
MODBUS_COIL = "1"  # Read/Write 1-bit Coil (Modbus FC 01, 05, 15)
MODBUS_DISCRETE = "2"  # Read-Only 1-bit Discrete Input (Modbus FC 02)
MODBUS_HOLDING = "3"  # Read/Write 16-bit Holding Register (Modbus FC 03, 06, 16)
MODBUS_INPUT = "4"  # Read-Only 16-bit Input Register (Modbus FC 04)

# Modbus Standard Address Boundaries
MIN_MODBUS_ADDRESS = 0
MAX_MODBUS_ADDRESS = 65535
DEFAULT_BITS_REGISTER_WIDTH = 16
MAX_DOCUMENT_INPUT_BYTES = 128 * 1024 * 1024

# WebdynSunPM Action Permissions (Field 11)
ACTION_WRITE_ONLY = "1"
ACTION_READ_ONLY = "4"

ALLOWED_ACTIONS = frozenset({"0", "1", "2", "4", "6", "7", "8", "9", "10"})
UNREPRESENTABLE_CLASSIC_SWAPS: frozenset[str] = frozenset(
    {
        "U16_W",
        "U16_WB",
        "I16_W",
        "I16_WB",
        "U32_B",
        "U32_WB",
        "I32_B",
        "I32_WB",
        "S32_B",
        "S32_WB",
        "F32_B",
        "F32_WB",
        "FLOAT32_B",
        "FLOAT32_WB",
    }
)
_READ_ACTIONS = frozenset({"R", "READ", "RO", "READ-ONLY", "READ ONLY", "4"})
_WRITE_ACTIONS = frozenset(
    {"RW", "W", "WRITE", "READ/WRITE", "READ-WRITE", "R/W", "WO", "WRITE-ONLY", "WRITE ONLY", "1"}
)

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

TYPE_SYNONYMS_COMPILED: tuple[tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"unsigned\s*(?:int(?:eger)?)?\s*64|uint64|\bu64\b|\bint64u\b"), "U64"),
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
    (re.compile(r"\b64\s*[-_]?\s*bits?\s+(?:signed(?:\s+int(?:eger)?)?|int(?:eger)?)\b"), "I64"),
    (re.compile(r"\b32\s*[-_]?\s*bits?\s+unsigned(?:\s+int(?:eger)?)?\b"), "U32"),
    (re.compile(r"\b32\s*[-_]?\s*bits?\s+(?:signed(?:\s+int(?:eger)?)?|int(?:eger)?)\b"), "I32"),
    (re.compile(r"\b16\s*[-_]?\s*bits?\s+unsigned(?:\s+int(?:eger)?)?\b"), "U16"),
    (re.compile(r"\b16\s*[-_]?\s*bits?\s+(?:signed(?:\s+int(?:eger)?)?|int(?:eger)?)\b"), "I16"),
    (re.compile(r"\b8\s*[-_]?\s*bits?\s+unsigned(?:\s+int(?:eger)?)?\b"), "U8"),
    (re.compile(r"\b8\s*[-_]?\s*bits?\s+(?:signed(?:\s+int(?:eger)?)?|int(?:eger)?)\b"), "I8"),
    (re.compile(r"\b(bit32|bitmap32|bits32|bit16|bitmap16|bits16|bit|bits|bitmap)\b"), "BITS"),
    (re.compile(r"\bqword\b"), "U64"),
    (re.compile(r"\bdword\b"), "U32"),
    (re.compile(r"\bword\b|\buword\b"), "U16"),
    (re.compile(r"\bbyte\b|\bubyte\b"), "U8"),
    (re.compile(r"^unsigned\s*(?:int(?:eger)?)?$|^uint$|^unsigned$"), "U16"),
    (re.compile(r"^signed\s*(?:int(?:eger)?)?$|^sint$|^int$"), "I16"),
    (re.compile(r"\bdate\s*time\b|\bdatetime\b"), "U32"),
    (re.compile(r"\b(?:ip4|ipv4)\b"), "IP"),
    (re.compile(r"\b(?:ip6|ipv6)\b"), "IPV6"),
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

_CSV_STRIP_CHARS = (
    " \t\n\r\v\f\u00a0\u0085\u00ad\u1680\u180e\ufeff\u3000"
    + "".join(chr(c) for c in range(0x2000, 0x200F + 1))
    + "".join(chr(c) for c in range(0x2028, 0x202F + 1))
    + "".join(chr(c) for c in range(0x205F, 0x206F + 1))
)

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

_VALID_SPECIAL_TYPES: frozenset[str] = frozenset(
    {"STRING", "STRING_W", "STRING_B", "STRING_WB", "BITS", "IP", "IPV6", "MAC", "RAW"}
)
_COMMON_VALID_NUMERIC: frozenset[str] = frozenset(
    {"U8", "U16", "U32", "U64", "I8", "I16", "I32", "I64", "F32", "F64"}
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
    {"u16", "u32", "i16", "i32", "s16", "s32", "u64", "i64", "f32", "f64"}
)


def peek_generator(iterable: Iterable[Any] | None) -> tuple[bool, Iterator[Any]]:
    """Checks if an iterable contains data without fully consuming it."""
    if iterable is None:
        return False, iter([])
    it = iter(iterable)
    try:
        first = next(it)
    except StopIteration:
        return False, iter([])
    return True, itertools.chain([first], it)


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
    template_mode: str = "input"
    address_offset: int = 0
    strict_validation: bool | None = None
    encoding: str = "utf-8"
    diagnostics: list[dict[str, Any]] | None = None
    address_convention: str = "none"
    byte_order: str | None = None
    sort_registers: bool = False
    deduplicate_policy: str = "warn"
    canonicalize_units: bool = False
    extract_units_from_name: bool = False

    def __post_init__(self) -> None:
        if self.input_file is not None:
            self.input_file = str(self.input_file)
        if self.output is not None:
            self.output = str(self.output)
        if self.address_convention not in {"none", "auto", "modicon5", "modicon6", "one_based"}:
            raise ValueError(f"Unknown address convention: {self.address_convention!r}")
        if self.byte_order is not None:
            norm_order = self.byte_order.strip().upper()
            if norm_order:
                if norm_order not in {"ABCD", "CDAB", "BADC", "DCBA"}:
                    raise ValueError(f"Unknown byte order: {self.byte_order!r}")
                self.byte_order = norm_order
            else:
                self.byte_order = None
        if self.deduplicate_policy not in {"warn", "drop", "strict"}:
            raise ValueError(f"Unknown deduplicate policy: {self.deduplicate_policy!r}")


@dataclass
class ValidationIssue:
    """Details a single error or warning encountered during definition validation."""

    line: int
    severity: str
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

    if s.isascii() and s.isdigit() and (not s.startswith("0") or s == "0"):
        return s

    addr_part = _ADDR_GROUPING_COMMA_RE.sub("", s)
    if not addr_part:
        return ""

    is_neg = addr_part.startswith("-")
    clean_addr = addr_part[1:] if is_neg else addr_part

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
