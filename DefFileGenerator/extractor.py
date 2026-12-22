#!/usr/bin/env python3
"""
Format-Agnostic Modbus Register Extractor Module.

This module provides high-throughput, memory-bounded extraction of tabular Modbus
register maps from manufacturer documentation in diverse formats:
    - Microsoft Excel (.xlsx, .xlsm, .xltx, .xltm) via openpyxl
    - Adobe PDF (.pdf) via pdfplumber
    - Delimited text (.csv, .tsv, .txt) via Python csv module and sniffer
    - Structured register lists and named Modbus banks (.json)
    - Extensible Markup Language (.xml) via defusedxml

Architecture & Pipeline:
    1. Stream Ingestion: Files are loaded into memory buffers or accessed as streams,
       preventing OS file descriptor lock contention on Windows systems.
    2. Smart Header Detection: Tables are scanned using keyword scoring to locate the
       true Modbus header row and merge multiline header banners. Non-register tables
       (e.g., communication parameters, document revision blocks) are filtered out.
    3. Inferred Fallback: When explicit headers are absent, column types are inferred
       statistically from cell value shapes (hex/decimal addresses, type codes, units).
    4. Two-Pass Heuristic Mapping: Target Webdyn fields (Address, Name, Type, etc.) are
       mapped to source column names using exact matching, synonym lookup, and fuzzy indicators.
    5. Normalization & Sanitization: Address whitespace is collapsed, register counts
       converted to byte lengths for strings, and gain divisors inverted to multipliers.
"""

from __future__ import annotations

import argparse
import csv
import difflib
import importlib
import importlib.util
import io
import itertools
import json
import logging
import math
import os
import re
import sys
import threading
import zipfile
from collections.abc import Iterable, Iterator, Sequence
from contextlib import nullcontext
from functools import lru_cache
from typing import Any, ClassVar

try:
    import xlrd as xlrd  # type: ignore[import-untyped]
except ImportError:
    xlrd = None

# Named logger for this module
logger = logging.getLogger("DefFileGenerator.extractor")

# Bound the rectangular traversal induced by worksheet dimensions, including
# sparse sheets whose last formatted cell is far beyond their register table.
MAX_EXCEL_SHEET_CELLS = 2_000_000
MAX_EXCEL_INPUT_BYTES = 128 * 1024 * 1024
MAX_EXCEL_ARCHIVE_BYTES = 128 * 1024 * 1024
MAX_EXCEL_ARCHIVE_MEMBER_BYTES = 64 * 1024 * 1024
MAX_EXCEL_ARCHIVE_MEMBERS = 4096
MAX_DOCUMENT_INPUT_BYTES = 128 * 1024 * 1024
MAX_PDF_PAGES = 10_000
MAX_HEADER_COLUMNS = 16_384


class ExtractionError(RuntimeError):
    """Input parsing or resource limits prevented complete register extraction."""


def _read_document_data(filepath: str) -> bytes:
    """Bound reads on the opened file, even if it grows during extraction."""
    data = io.BytesIO()
    with open(filepath, "rb") as source:
        while chunk := source.read(min(65536, MAX_DOCUMENT_INPUT_BYTES + 1 - data.tell())):
            if data.tell() + len(chunk) > MAX_DOCUMENT_INPUT_BYTES:
                raise ExtractionError(
                    f"Document exceeds the maximum input size of {MAX_DOCUMENT_INPUT_BYTES} bytes."
                )
            data.write(chunk)
    return data.getvalue()


def is_delimited_text(path: str | os.PathLike[str]) -> bool:
    """Recognize tabular TXT inputs without treating adjacent release notes as manuals."""
    with open(path, "rb") as stream:
        sample = stream.read(4096)
    first_line = sample.split(b"\n", 1)[0]
    return any(separator in first_line for separator in (b",", b";", b"\t"))


def _read_excel_data(filepath: str) -> bytes:
    with open(filepath, "rb") as source:
        size = os.fstat(source.fileno()).st_size
        if size > MAX_EXCEL_INPUT_BYTES:
            raise ExtractionError(
                f"Excel workbook exceeds the maximum input size of {MAX_EXCEL_INPUT_BYTES} bytes."
            )
        data = source.read(size + 1)
    if len(data) != size:
        raise ExtractionError("Excel workbook changed size while being read.")
    return data


class _BoundedZipStream:
    """File-like wrapper that bounds decompressed bytes read from a ZipExtFile."""

    def __init__(
        self,
        stream: Any,
        member_limit: int,
        total_remaining: int,
    ) -> None:
        self._stream = stream
        self._member_limit = member_limit
        self._total_remaining = total_remaining
        self.bytes_read = 0

    def read(self, size: int = -1) -> bytes:
        max_allowed = min(
            self._member_limit - self.bytes_read,
            self._total_remaining - self.bytes_read,
        )
        if size is None or size < 0:
            chunk: bytes = self._stream.read(max_allowed + 1)
        else:
            chunk = self._stream.read(min(size, max_allowed + 1))
        self.bytes_read += len(chunk)
        if self.bytes_read > self._member_limit:
            raise ExtractionError(
                "Excel workbook exceeds the maximum expanded archive member size "
                f"of {MAX_EXCEL_ARCHIVE_MEMBER_BYTES} bytes."
            )
        if self.bytes_read > self._total_remaining:
            raise ExtractionError(
                "Excel workbook exceeds the maximum expanded archive size "
                f"of {MAX_EXCEL_ARCHIVE_BYTES} bytes."
            )
        return chunk


def _check_excel_archive(data: bytes) -> None:
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        members = archive.infolist()
        if len(members) > MAX_EXCEL_ARCHIVE_MEMBERS:
            raise ExtractionError(
                f"Excel workbook exceeds the maximum archive member count of {MAX_EXCEL_ARCHIVE_MEMBERS}."
            )
        if any(member.file_size > MAX_EXCEL_ARCHIVE_MEMBER_BYTES for member in members):
            raise ExtractionError(
                "Excel workbook exceeds the maximum expanded archive member size "
                f"of {MAX_EXCEL_ARCHIVE_MEMBER_BYTES} bytes."
            )
        if sum(member.file_size for member in members) > MAX_EXCEL_ARCHIVE_BYTES:
            raise ExtractionError(
                "Excel workbook exceeds the maximum expanded archive size "
                f"of {MAX_EXCEL_ARCHIVE_BYTES} bytes."
            )
        # openpyxl expands merged ranges before exposing worksheet dimensions.
        # Validate those ranges on compressed input before allowing it to allocate cells,
        # and bound actual decompressed bytes across all members against spoofed headers.
        total_decompressed = 0
        for member in members:
            with archive.open(member) as raw_member:
                bounded = _BoundedZipStream(
                    raw_member,
                    MAX_EXCEL_ARCHIVE_MEMBER_BYTES,
                    MAX_EXCEL_ARCHIVE_BYTES - total_decompressed,
                )
                if member.filename.startswith("xl/worksheets/") and member.filename.endswith(
                    ".xml"
                ):
                    _check_merged_ranges(bounded)
                else:
                    while bounded.read(65536):
                        pass
                total_decompressed += bounded.bytes_read


def _check_merged_ranges(sheet: Any) -> None:
    if not HAS_DEFUSEDXML:
        raise ExtractionError("defusedxml is required to inspect Excel worksheet XML.")
    if not HAS_OPENPYXL or openpyxl is None:
        raise ExtractionError("openpyxl is required to inspect Excel worksheet XML.")
    total = 0
    try:
        from openpyxl.utils import range_boundaries

        for _, element in ET.iterparse(sheet, forbid_dtd=True):
            if element.tag.rsplit("}", 1)[-1] == "mergeCell":
                x1, y1, x2, y2 = range_boundaries(element.attrib["ref"])
                if None in (x1, x2, y1, y2) or x1 > x2 or y1 > y2:
                    raise ExtractionError("Invalid merged Excel cell bounds.")
                total += (x2 - x1 + 1) * (y2 - y1 + 1)
                if total > MAX_EXCEL_SHEET_CELLS:
                    raise ExtractionError(
                        f"Excel merged regions exceed {MAX_EXCEL_SHEET_CELLS} cells."
                    )
            element.clear()
    except SECURITY_EXCEPTIONS + XML_PARSE_ERRORS + (KeyError, ValueError, TypeError) as exc:
        raise ExtractionError(f"Invalid worksheet XML or merged cell range: {exc}") from exc


# -----------------------------------------------------------------------------
# Optional Dependencies and Safe Parser Fallbacks
# -----------------------------------------------------------------------------


class _LazyModule:
    """Defer a heavy optional import (~0.2 s each) until its first attribute access.

    Keeps CLI start-up fast for commands that never read Excel or PDF documents,
    while preserving the module-level names that callers and tests rely on.
    """

    def __init__(self, name: str) -> None:
        self._name = name
        self._module: Any = None
        self._lock = threading.Lock()

    def __getattr__(self, attr: str) -> Any:
        if self._module is None:
            with self._lock:
                if self._module is None:
                    self._module = importlib.import_module(self._name)
        return getattr(self._module, attr)


HAS_OPENPYXL = importlib.util.find_spec("openpyxl") is not None
openpyxl: Any = _LazyModule("openpyxl") if HAS_OPENPYXL else None

HAS_PDFPLUMBER = importlib.util.find_spec("pdfplumber") is not None
pdfplumber: Any = _LazyModule("pdfplumber") if HAS_PDFPLUMBER else None


@lru_cache(maxsize=1)
def _pdf_errors() -> tuple[type[BaseException], ...]:
    """Exception types raised by the PDF backend for malformed documents."""
    try:
        from pdfminer.pdfparser import PDFSyntaxError
        from pdfplumber.utils.exceptions import PdfminerException
    except ImportError:
        return (Exception,)
    return (PDFSyntaxError, PdfminerException)


SECURITY_EXCEPTIONS: tuple[type[BaseException], ...]
try:
    from defusedxml import ElementTree as ET
    from defusedxml.common import (
        DefusedXmlException,
        DTDForbidden,
        EntitiesForbidden,
        ExternalReferenceForbidden,
    )

    HAS_DEFUSEDXML = True
    SECURITY_EXCEPTIONS = (
        DefusedXmlException,
        DTDForbidden,
        EntitiesForbidden,
        ExternalReferenceForbidden,
    )
except ImportError:
    HAS_DEFUSEDXML = False
    SECURITY_EXCEPTIONS = (Exception,)

XML_PARSE_ERRORS: tuple[type[BaseException], ...]
try:
    from defusedxml.ElementTree import ParseError as DefusedParseError

    XML_PARSE_ERRORS = (DefusedParseError,)
except ImportError:
    XML_PARSE_ERRORS = (Exception,)

# Import core generator utilities
try:
    from DefFileGenerator.def_gen import Generator as Generator
    from DefFileGenerator.def_gen import peek_generator as peek_generator
    from DefFileGenerator.io_utils import paths_refer_to_same_file as paths_refer_to_same_file
    from DefFileGenerator.io_utils import staged_text_output as staged_text_output
    from DefFileGenerator.knowledge_miner import (
        infer_action_code as infer_action_code,
    )
    from DefFileGenerator.knowledge_miner import (
        infer_webdyn_tag as infer_webdyn_tag,
    )
    from DefFileGenerator.knowledge_miner import (
        parse_function_code_from_text as parse_function_code_from_text,
    )
except ImportError:
    from .def_gen import Generator as Generator
    from .def_gen import peek_generator as peek_generator
    from .io_utils import paths_refer_to_same_file as paths_refer_to_same_file
    from .io_utils import staged_text_output as staged_text_output
    from .knowledge_miner import (
        infer_action_code as infer_action_code,
    )
    from .knowledge_miner import (
        infer_webdyn_tag as infer_webdyn_tag,
    )
    from .knowledge_miner import (
        parse_function_code_from_text as parse_function_code_from_text,
    )

# -----------------------------------------------------------------------------
# Pre-compiled Regex Patterns for Extractor Performance
# -----------------------------------------------------------------------------

RE_CLEAN_WHITESPACE = re.compile(r"\s+")
RE_HEX_OR_DEC = re.compile(r"^(0x[0-9a-fA-F]+|[0-9a-fA-F]+[hH]|\d{1,5})$")
RE_ADDR_RANGE = re.compile(
    r"^(0x[0-9a-fA-F]+|[0-9a-fA-F]+h?|\d{1,5})\s*([-\u2013\u2014~]|--|\.\.|to)\s*(0x[0-9a-fA-F]+|[0-9a-fA-F]+h?|\d{1,5})$",
    re.IGNORECASE,
)
RE_FIRST_ADDR_CANDIDATE = re.compile(
    r"^(?:0x[0-9a-fA-F]+|[0-9a-fA-F]+h?)(?:[,\s\-\u2013\u2014~./]+(?:0x[0-9a-fA-F]+|[0-9a-fA-F]+h?))*$",
    re.IGNORECASE,
)
RE_HEURISTIC_TYPE = re.compile(r"^(u|i|s|f|str|bit|bitmap|bitfield)\s*\d*$", re.IGNORECASE)
RE_HEURISTIC_RW = re.compile(r"^(ro|rw|wo|r|w)$", re.IGNORECASE)
RE_HEURISTIC_UNIT = re.compile(r"^(v|a|w|kw|kwh|mwh|var|kvar|hz|%|deg|c|℃)$", re.IGNORECASE)
RE_COMPACT_DIGITS = re.compile(r"^\d+$")
RE_HEADER_ALNUM = re.compile(r"[^a-z0-9]+")

# -----------------------------------------------------------------------------
# Domain Keyword Sets (Frozen for O(1) Fast Membership Checks)
# -----------------------------------------------------------------------------

MODBUS_HEADER_KEYWORDS = frozenset(
    {
        "address",
        "addr",
        "adresse",
        "register",
        "reg",
        "registre",
        "modbuspar",
        "modbus par",
        "modbusserialaddress",
        "param#",
        "param #",
        "name",
        "description",
        "meaning",
        "nom",
        "point",
        "point table",
        "point name",
        "signal",
        "signal name",
        "data name",
        "designation",
        "désignation",
        "grandeur",
        "parameter",
        "paramètre",
        "commandword",
        "channel",
        "kanal",
        "bezeichnung",
        "type",
        "datatype",
        "typology",
        "dataelement",
        "data element",
        "format",
        "unit",
        "unité",
        "einheit",
        "r/w",
        "rw",
        "action",
        "access",
        "accès",
        "zugriff",
        "scale",
        "factor",
        "ratedvalue",
        "rated value",
        "nominalvalue",
        "nominal value",
        "gain",
        "offset",
        "length",
        "size",
        "res.",
        "start reg",
        # Multilingual Chinese keywords
        "地址",
        "寄存器",
        "信号名称",
        "数据名称",
        "点名",
        "数据类型",
        "单位",
        "读写",
        "增益",
    }
)

PDF_METADATA_KEYWORDS = frozenset(
    {
        "prepared by",
        "firmware team",
        "doc no",
        "sheet:",
        "page of",
        "drawing no",
        "confidential",
        "all rights reserved",
    }
)

PDF_COMM_KEYWORDS = frozenset(
    {
        "baud rate",
        "parity",
        "data bits",
        "stop bits",
        "check (parity) bit",
        "interface",
        "subnet",
        "gateway",
        "tcp port",
        "port number",
    }
)

NAME_INDICATOR_TERMS = frozenset(
    {
        "description",
        "desc",
        "name",
        "nom",
        "designation",
        "désignation",
        "parameter",
        "param",
        "variable",
        "signal",
        "label",
        "bezeichnung",
        "信号名称",
        "数据名称",
    }
)

NON_ADDRESS_COLUMN_TERMS = frozenset(
    {
        "country",
        "region",
        "standard",
        "category",
        "degree",
        "version",
        "date",
        "time",
        "team",
        "firmware",
    }
)


@lru_cache(maxsize=2048)
def _cached_header_score(source: str, patterns: tuple[str, ...]) -> float:
    """Cache repeated vendor headings, never arbitrary register values or long descriptions."""
    best = 0.0
    for pattern in patterns:
        compact = RE_HEADER_ALNUM.sub("", pattern.lower())
        if len(compact) < 4:
            continue
        for candidate in (source, source[::-1]):
            matcher = difflib.SequenceMatcher(None, candidate, compact)
            if matcher.real_quick_ratio() > best and matcher.quick_ratio() > best:
                best = max(best, matcher.ratio())
    return best


_JSON_FIELDS = {
    "address": "Address",
    "name": "Name",
    "type": "Type",
    "data_type": "Type",
    "factor": "Factor",
    "scale_factor": "Factor",
    "scalefactor": "ScaleFactor",
    "offset": "Offset",
    "gain": "Gain",
    "unit": "Unit",
    "units": "Unit",
    "access": "Action",
    "action": "Action",
    "registertype": "RegisterType",
    "function_code": "RegisterType",
    "tag": "Tag",
    "length": "Length",
}


def _json_float(token: str) -> float:
    # Preserve the distinction between an explicit zero and numeric underflow.
    number = float(token)
    if not math.isfinite(number) or (
        number == 0 and re.search(r"[1-9]", token.lower().partition("e")[0])
    ):
        raise ExtractionError("JSON numeric value outside the supported range.")
    return number


def _unique_json_fields(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    result = dict(pairs)
    if len(result) != len(pairs):
        raise ExtractionError("Duplicate JSON field.")
    return result


def _json_register(item: Any, fc: str | None) -> dict[str, Any]:
    """Resolve aliases per register, keeping source keys available for custom mappings."""
    if not isinstance(item, dict):
        raise ExtractionError("Expected a JSON register object.")
    canonical: dict[str, Any] = {}
    for key, value in item.items():
        field = _JSON_FIELDS.get(key.strip().casefold())
        if not field:
            continue
        if field in canonical and (
            type(canonical[field]) is not type(value) or canonical[field] != value
        ):
            raise ExtractionError(f"Conflicting JSON fields for {field}.")
        if isinstance(value, (bool, list, dict)) or (
            isinstance(value, float) and not math.isfinite(value)
        ):
            raise ExtractionError(f"Invalid JSON register value for {field}.")
        if field in {"Factor", "Gain", "Offset", "ScaleFactor"} and value not in (None, ""):
            if not math.isfinite(Generator._parse_numeric(value, default=math.nan)):
                raise ExtractionError(f"Invalid JSON numeric value for {field}.")
        canonical[field] = value
    if fc is not None:
        supplied = canonical.get("RegisterType")
        if supplied not in (None, ""):
            try:
                actual = Generator(strict=True)._determine_info1(str(supplied), 1)
            except ValueError as exc:
                raise ExtractionError("Invalid JSON function code") from exc
            if actual != fc:
                raise ExtractionError("JSON function code conflicts with register bank")
        canonical["RegisterType"] = fc
    return {**canonical, **{key: value for key, value in item.items() if key not in canonical}}


# -----------------------------------------------------------------------------
# Extractor Class
# -----------------------------------------------------------------------------


_REGISTER_TYPES = {
    "1": "Coil",
    "2": "Discrete Input",
    "3": "Holding Register",
    "4": "Input Register",
}
_SECTION_CODE = re.compile(
    r"\b(?:function(?:\s+code)?|code\s+fonction|fc)\s*(?:[:=]\s*)?"
    r"(0x(?:0[1-6f]|1[056])|0?[1-6]|1[056])\b",
    re.IGNORECASE,
)
_SECTION_LABEL = re.compile(
    r"\b(?:read coils?|write coils?|multiple coils?|single coils?|discrete inputs?|"
    r"input registers?|holding registers?)\b",
    re.IGNORECASE,
)
_CODE_ALIASES = Generator().register_type_map


def _section_register_type(text: str) -> str | None:
    """Only explicit section labels may establish a default function code."""
    code = _SECTION_CODE.search(text)
    if code:
        token = code[1].casefold()
        return _REGISTER_TYPES[_CODE_ALIASES["15" if token == "0x0f" else token]]
    if _SECTION_LABEL.search(text):
        return _REGISTER_TYPES[parse_function_code_from_text(text)]
    return None


class Extractor:
    """
    Extracts, maps, and normalizes Modbus registers from various manufacturer formats.

    Attributes:
        mapping: Optional user-supplied dictionary mapping target fields to source column names.
        COLUMN_MAPPING: Comprehensive dictionary of standard synonyms for Modbus table headers.
    """

    COLUMN_MAPPING: ClassVar[dict[str, list[str]]] = {
        "RegisterType": [
            "register type",
            "reg type",
            "modbus type",
            "registertype",
            "register_type",
            "type de registre",
            "info1",
            "function",
            "function code",
            "code fonction",
            "fonction",
            "modbus function",
            "modbus fc",
            "fc code",
            "fc no",
            "fcno",
            "fc",
            "fun",
        ],
        "Address": [
            "address",
            "addr",
            "register",
            "reg",
            "index",
            "info2",
            "adresse",
            "start reg (dec)",
            "start reg",
            "start register",
            "start address",
            "registre",
            "adresse modbus",
            "registre modbus",
            "reg (dec)",
            "reg(dec)",
            "dec reg",
            "hex reg",
            "adresse (dec)",
            "adresse (déc)",
            "address (dec)",
            "address(dec)",
            "modbus address",
            "modbus register",
            "register address",
            "modbus-adresse",
            "modbus-register-adresse",
            "registeradresse",
            "modbuspar.",
            "modbuspar",
            "modbus par.",
            "modbus par",
            "modbus-par",
            "modbus serial address",
            "modbusserialaddress",
            "modbus-serial-address",
            "param#",
            "param #",
            "point table",
            "point index",
            "offset",
            "logical address",
            "adresse registre [hex]",
            "adresse registre",
            "adresse [hex]",
            "registre [hex]",
            "high byte",
            "high-byte",
            "highbyte",
            "地址",
            "地址 (dec)",
            "地址(dec)",
            "寄存器地址",
            "寄存器",
        ],
        "HighByte": [
            "high byte",
            "high-byte",
            "highbyte",
            "high",
            "octet de poids fort",
            "poids fort",
        ],
        "LowByte": [
            "low byte",
            "low-byte",
            "lowbyte",
            "low",
            "octet de poids faible",
            "poids faible",
        ],
        "Name": [
            "name",
            "description",
            "meaning",
            "parameter",
            "parameter name",
            "parametername-param#",
            "parameter name-param#",
            "parametername-param# nu",
            "parameter name-param# nu",
            "variable",
            "signal",
            "signal name",
            "data name",
            "point",
            "point name",
            "designation",
            "désignation",
            "channel",
            "kanal",
            "bezeichnung",
            "nom",
            "grandeur",
            "quantity",
            "register",
            "function",
            "fonction",
            "信号名称",
            "数据名称",
            "点名",
            "参数名称",
            "名称",
        ],
        "Type": [
            "data type",
            "datatype",
            "type",
            "typology",
            "dataelement",
            "data element",
            "dataelement type",
            "data element type",
            "dataelement\ntype",
            "parametertype",
            "parameter type",
            "format",
            "info3",
            "type de données",
            "type de donnees",
            "format de données",
            "data format",
            "format / daten-typ",
            "daten-typ",
            "数据类型",
            "格式",
        ],
        "Unit": [
            "unit",
            "units",
            "unité",
            "unite",
            "eng unit",
            "eng. unit",
            "eng units",
            "eng. units",
            "engineering unit",
            "einheit",
            "单位",
        ],
        "Tag": ["tag"],
        "Action": ["action", "access", "accès", "acces"],
        "ReadWrite": [
            "read/write",
            "read/ write",
            "read write",
            "r/w",
            "lecture/écriture",
            "lecture/ecriture",
            "l/e",
            "rd/wr",
            "zugriff",
            "access mode",
            "property",
            "读写",
            "读/写",
        ],
        "Factor": [
            "scale",
            "factor",
            "multiplier",
            "ratio",
            "coefa",
            "coef_a",
            "res.",
            "resolution",
            "résolution",
            "accuracy",
            "precision",
            "ratedvalue",
            "rated value",
            "nominalvalue",
            "nominal value",
            "facteur",
            "faktor",
            "auflösung",
        ],
        "Gain": [
            "gain",
            "增益",
            "比例",
        ],
        "Offset": [
            "offset",
            "bias",
            "coefficient b",
            "coefb",
            "coef_b",
            "décalage",
            "偏置",
        ],
        "ScaleFactor": ["scalefactor", "scale factor"],
        "Length": [
            "length",
            "len",
            "size",
            "count",
            "quantity",
            "qty",
            "nb registers",
            "number of reg",
            "number of regs",
            "nb of reg",
            "no. of reg",
            "no of reg",
            "number of registers",
            "长度",
        ],
        "StartBit": ["startbit", "start bit", "bit offset", "start_bit"],
    }

    def __init__(self, mapping: dict[str, str] | None = None) -> None:
        """
        Initializes an Extractor instance.

        Args:
            mapping: Optional explicit target-to-source column name mapping dictionary.
        """
        self.mapping = mapping or {}
        self.diagnostics: list[dict[str, Any]] | None = None

    def _report(self, line: int, code: str, field: str, message: str) -> None:
        if self.diagnostics is not None:
            self.diagnostics.append(
                {"line": line, "code": code, "field": field, "message": message}
            )

    @staticmethod
    def normalize_type(t: Any) -> str:
        """
        Normalizes a data type description using the Generator's normalization logic.

        Args:
            t: Raw data type description.

        Returns:
            str: Normalized data type code.
        """
        return Generator.normalize_type(t)

    @staticmethod
    def _fuzzy_header_score(source: str, patterns: Iterable[str]) -> float:
        """Recognize PDF headers whose glyph order was fragmented or reversed.

        Some vendor PDFs store rotated table headings in reverse drawing order.  Text
        extraction consequently turns ``Address`` into ``s s e r d d a`` and
        ``Data type`` into ``e p y t a at D``.  Matching is deliberately restricted
        to reasonably long header labels to avoid treating short values as columns.
        """
        source_compact = RE_HEADER_ALNUM.sub("", source.lower())
        if not 4 <= len(source_compact) <= 256:
            return 0.0
        return _cached_header_score(source_compact, tuple(patterns))

    @staticmethod
    def _fuzzy_header_matches(source: str, patterns: Iterable[str]) -> bool:
        return Extractor._fuzzy_header_score(source, patterns) >= 0.75

    @staticmethod
    def _infer_table_columns(table: list[list[Any]]) -> list[str] | None:
        """
        Infers header column roles by analyzing data patterns across table rows.

        Used when a PDF or Excel document has no header text row and starts
        immediately with register records.

        Args:
            table: 2D list of extracted table cells.

        Returns:
            Optional[list[str]]: Inferred header row strings, or None if detection fails.
        """
        if not table or len(table) < 1:
            return None
        cols_count = max(len(r) for r in table)
        col_scores = {
            c: {
                "addr": 0,
                "preferred_addr": 0,
                "type": 0,
                "rw": 0,
                "len": 0,
                "name": 0,
                "unit": 0,
                "gain": 0,
            }
            for c in range(cols_count)
        }
        if not col_scores:
            return None

        for row in table[:10]:
            for c, val in enumerate(row):
                if val is None:
                    continue
                v_clean = RE_CLEAN_WHITESPACE.sub("", str(val).strip())
                if RE_HEX_OR_DEC.match(v_clean):
                    try:
                        if v_clean.lower().endswith("h"):
                            val_int = int(v_clean[:-1], 16)
                        else:
                            val_int = int(v_clean, 0)
                        if 0 <= val_int <= 65535:
                            col_scores[c]["addr"] += 1
                            # Preserve the preference for register-map addresses
                            # over small row indices/counts when both are present.
                            if (
                                v_clean.startswith("0x")
                                or v_clean.lower().endswith("h")
                                or val_int >= 1000
                            ):
                                col_scores[c]["preferred_addr"] += 1
                    except ValueError:
                        pass
                if RE_HEURISTIC_TYPE.match(v_clean):
                    col_scores[c]["type"] += 1
                if RE_HEURISTIC_RW.match(v_clean):
                    col_scores[c]["rw"] += 1
                if v_clean in ("1", "2", "4", "8", "10", "15", "16", "32"):
                    col_scores[c]["len"] += 1
                if v_clean in ("1", "10", "100", "1000", "10000"):
                    col_scores[c]["gain"] += 1
                if RE_HEURISTIC_UNIT.match(v_clean):
                    col_scores[c]["unit"] += 1
                if len(str(val).strip()) > 3 and not RE_COMPACT_DIGITS.match(v_clean):
                    col_scores[c]["name"] += 1

        address_candidates = [c for c in col_scores if col_scores[c]["addr"]]
        if len(address_candidates) > 1 and not any(
            col_scores[c]["preferred_addr"] for c in address_candidates
        ):
            # Small addresses and numeric row indices/lengths have the same shape.
            # Require a header or explicit mapping instead of guessing between them.
            return None

        addr_col = max(
            col_scores.keys(),
            key=lambda c: (col_scores[c]["preferred_addr"], col_scores[c]["addr"]),
        )
        type_col = max(col_scores.keys(), key=lambda c: col_scores[c]["type"])

        if (
            col_scores[addr_col]["addr"] >= 1
            and col_scores[type_col]["type"] >= 1
            and addr_col != type_col
        ):
            headers = [""] * cols_count
            headers[addr_col] = "Address"
            headers[type_col] = "Type"
            used = {addr_col, type_col}
            for attr, pat_name in [
                ("ReadWrite", "rw"),
                ("Name", "name"),
                ("Length", "len"),
                ("Unit", "unit"),
                ("Gain", "gain"),
            ]:
                cands = [c for c in col_scores if c not in used and col_scores[c][pat_name] >= 1]
                if cands:
                    best_c = max(cands, key=lambda c: col_scores[c][pat_name])
                    headers[best_c] = attr
                    used.add(best_c)
            return headers

        return None

    @staticmethod
    def _is_secondary_header_row(row: Iterable[Any]) -> bool:
        """
        Determines whether a table row is a secondary column header row.

        Guards against false positives:
        - Never treats a row starting with a numeric Modbus address as a header.
        - Requires an explicit address indicator keyword (address, addr, reg, point, offset).
        - Requires at least one secondary column indicator keyword (name, type, unit, etc.).
        """
        row_list = list(row)
        if not row_list:
            return False

        row_non_empty = [c for c in row_list if c is not None and str(c).strip()]
        if len(row_non_empty) < 3:
            return False

        # If any cell is long explanatory prose, this is a documentation note or data row
        if any(len(str(c).strip()) > 50 for c in row_non_empty):
            return False

        # Guard against data rows: leading cells must not contain numeric addresses, hex values, or address ranges
        for c in row_list[:5]:
            if isinstance(c, (int, float)):
                return False
            if c is not None:
                c_str = str(c).strip()
                if c_str and (
                    RE_HEX_OR_DEC.match(c_str)
                    or RE_ADDR_RANGE.match(c_str)
                    or (c_str.lower().endswith("h") and c_str[:-1].isalnum())
                ):
                    return False

        addr_kw = (
            "address",
            "addr",
            "adresse",
            "registre",
            "register",
            "start reg",
            "point table",
            "point index",
        )
        other_kw = (
            "name",
            "description",
            "nom",
            "designation",
            "désignation",
            "type",
            "format",
            "datatype",
            "unit",
            "unité",
            "accuracy",
            "gain",
            "factor",
            "r/w",
            "rw",
            "action",
            "access",
        )
        has_addr = any(
            any(re.search(r"\b" + re.escape(k) + r"\b", str(c).lower()) for k in addr_kw)
            for c in row_non_empty
        )
        has_other = any(
            any(re.search(r"\b" + re.escape(k) + r"\b", str(c).lower()) for k in other_kw)
            for c in row_non_empty
        )
        return has_addr and has_other

    @staticmethod
    def _evaluate_formula_cell(val: Any, evaluated_rows: list[list[Any]]) -> Any:
        """
        Evaluates simple formulas embedded in spreadsheet cells (e.g. from openpyxl without cached values).
        Supports:
            - HEX2DEC formulas: =HEX2DEC("7530") -> 30000
            - Constant arithmetic: =40001+1 -> 40002
            - Arithmetic on previously read cells: =A2+1 -> value of A2 + 1
            - Quoted strings: ="Voltage" -> "Voltage"
        """
        if not isinstance(val, str) or not val.startswith("="):
            return val
        expr = val[1:].strip()
        m_hex = re.match(r"^HEX2DEC\s*\(\s*[\"']?([0-9a-fA-F]+)[\"']?\s*\)$", expr, re.IGNORECASE)
        if m_hex:
            try:
                return int(m_hex.group(1), 16)
            except ValueError:
                pass
        m_ref = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})", expr)
        if m_ref:
            column = 0
            for letter in m_ref[1].upper():
                column = column * 26 + ord(letter) - ord("A") + 1
            row_idx = int(m_ref[2]) - 1
            col_idx = column - 1
            if 0 <= row_idx < len(evaluated_rows) and 0 <= col_idx < len(evaluated_rows[row_idx]):
                referenced = evaluated_rows[row_idx][col_idx]
                if referenced is not None:
                    return referenced
            return val
        m_rel = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})\s*([+-])\s*(\d+)", expr)
        if m_rel:
            column = 0
            for letter in m_rel[1].upper():
                column = column * 26 + ord(letter) - ord("A") + 1
            try:
                referenced = evaluated_rows[int(m_rel[2]) - 1][column - 1]
                base = int(str(referenced).strip(), 0)
                delta = int(m_rel[4])
                return base + delta if m_rel[3] == "+" else base - delta
            except (ValueError, IndexError) as exc:
                raise ExtractionError("Unresolved Excel arithmetic formula reference.") from exc
        m_arith = re.match(r"^(\d+)\s*([+-])\s*(\d+)$", expr)
        if m_arith:
            base = int(m_arith.group(1))
            delta = int(m_arith.group(3))
            return base + delta if m_arith.group(2) == "+" else base - delta
        m_str = re.match(r"^[\"'](.*)[\"']$", expr)
        if m_str:
            return m_str.group(1)
        return val

    @staticmethod
    def _process_sheet_rows(rows: Sequence[Sequence[Any]]) -> Iterator[dict[str, Any]]:
        """
        Processes raw extracted worksheet rows into dictionary rows with header detection,
        function code recognition, and secondary header filtering.
        """
        if not rows:
            return

        # Normalize float representations of integers (e.g. 1.0 -> 1) from openpyxl / xlrd
        # and evaluate simple formula strings
        evaluated_rows: list[list[Any]] = []
        for r in rows:
            new_r: list[Any] = []
            evaluated_rows.append(new_r)
            for c in r:
                c_eval = Extractor._evaluate_formula_cell(c, evaluated_rows)
                if isinstance(c_eval, float) and c_eval.is_integer():
                    new_r.append(int(c_eval))
                else:
                    new_r.append(c_eval)
        rows = evaluated_rows

        # Smart header detection: check up to first 15 rows for known Modbus columns
        best_idx = 0
        best_score = 0
        for idx, r in enumerate(rows[:15]):
            if not r:
                continue
            score = sum(
                1
                for c in r
                if c is not None and any(k in str(c).lower() for k in MODBUS_HEADER_KEYWORDS)
            )
            if score > best_score:
                best_score = score
                best_idx = idx

        if best_score >= 2:
            header_row = list(rows[best_idx])
            # If compound header row (e.g. category row above subheaders), fill empty header cells from previous row
            if best_idx > 0:
                prev_row = rows[best_idx - 1]
                prev_text = " ".join(
                    str(c) for c in prev_row if c is not None and str(c).strip()
                ).lower()
                if not any(
                    k in prev_text
                    for k in ("function code", "code fonction", "registre", "register type")
                ):
                    for c_idx in range(len(header_row)):
                        if (
                            header_row[c_idx] is None or str(header_row[c_idx]).strip() == ""
                        ) and c_idx < len(prev_row):
                            if prev_row[c_idx] is not None and str(prev_row[c_idx]).strip():
                                header_row[c_idx] = prev_row[c_idx]
            data_rows = rows[best_idx + 1 :]
        else:
            first_non_empty = 0
            for idx, r in enumerate(rows):
                if any(cell is not None and str(cell).strip() for cell in r):
                    first_non_empty = idx
                    break
            header_row = rows[first_non_empty]
            data_rows = rows[first_non_empty + 1 :]

            # Infer from row samples when explicit header is absent
            inferred = Extractor._infer_table_columns(
                [list(r) for r in rows[first_non_empty : first_non_empty + 15]]
            )
            if inferred is not None:
                header_row = inferred
                data_rows = rows[first_non_empty:]

        headers = [str(h).strip() if h is not None else "" for h in header_row]
        current_reg_type = ""
        for pre_row in rows[:best_idx]:
            pre_text = " ".join(str(c) for c in pre_row if c is not None)
            current_reg_type = _section_register_type(pre_text) or current_reg_type

        for row in data_rows:
            row_non_empty = [str(c).strip() for c in row if c is not None and str(c).strip()]
            if not row_non_empty:
                continue
            if len(row_non_empty) <= 2 and not any(
                RE_FIRST_ADDR_CANDIDATE.fullmatch(c) for c in row_non_empty
            ):
                current_reg_type = (
                    _section_register_type(" ".join(row_non_empty)) or current_reg_type
                )

            # Check if this row is a secondary table header row
            if Extractor._is_secondary_header_row(row):
                new_headers = [str(h).strip() if h is not None else "" for h in row]
                # Preserve prior non-empty column headers if the secondary row left that cell blank
                for h_idx in range(min(len(headers), len(new_headers))):
                    if not new_headers[h_idx] and headers[h_idx]:
                        new_headers[h_idx] = headers[h_idx]
                headers = new_headers
                continue

            row_dict = {
                headers[i]: cell for i, cell in enumerate(row) if i < len(headers) and headers[i]
            }
            if current_reg_type:
                # A synthesized RegisterType would mask an explicit FC alias in map_and_clean.
                code_key = next(
                    (
                        k
                        for k in row_dict
                        if k.casefold() in Extractor.COLUMN_MAPPING["RegisterType"]
                    ),
                    "RegisterType",
                )
                if row_dict.get(code_key) in (None, ""):
                    row_dict[code_key] = current_reg_type
            yield row_dict

    def _iter_excel_sheets(
        self,
        filepath: str,
        sheet_name: str | None = None,
    ) -> Iterator[tuple[str, Iterator[dict[str, Any]]]]:
        """
        Internal workbook reader yielding ``(sheet_name, rows_iterator)`` pairs while
        opening and validating the Excel archive once per workbook.
        """
        if not os.path.exists(filepath):

            def missing_file_gen() -> Iterator[dict[str, Any]]:
                logging.error(f"Excel file not found: {filepath}")
                yield from ()

            yield ("", missing_file_gen())
            return

        def unreadable_workbook(exc: Exception) -> Iterator[dict[str, Any]]:
            logging.error(f"File IO Error extracting from Excel {filepath}: {exc}")
            yield from ()

        try:
            file_data = _read_excel_data(filepath)
        except OSError as exc:
            yield ("", unreadable_workbook(exc))
            return

        def legacy_sheets(workbook: Any) -> Iterator[tuple[str, Iterator[dict[str, Any]]]]:
            names = workbook.sheet_names()
            for name in [sheet_name] if sheet_name else names:

                def sheet_generator_xls(name: str = name) -> Iterator[dict[str, Any]]:
                    if name not in names:
                        logging.error(f"Sheet '{name}' not found in {filepath}")
                        return
                    ws = workbook.sheet_by_name(name)
                    effective_cols = ws.ncols
                    if ws.nrows * effective_cols > MAX_EXCEL_SHEET_CELLS:
                        raise ExtractionError(
                            f"Sheet '{name}' exceeds the maximum expanded worksheet size "
                            f"of {MAX_EXCEL_SHEET_CELLS} cells."
                        )
                    raw_rows = [
                        [ws.cell_value(r, c) for c in range(effective_cols)]
                        for r in range(ws.nrows)
                    ]
                    if raw_rows and effective_cols:
                        for rlow, rhigh, clow, chigh in ws.merged_cells:
                            if rlow >= len(raw_rows) or clow >= effective_cols:
                                continue
                            top_left = raw_rows[rlow][clow]
                            if top_left is not None:
                                for r in range(rlow, min(rhigh, len(raw_rows))):
                                    for c in range(clow, min(chigh, effective_cols)):
                                        if (
                                            raw_rows[r][c] is None
                                            or str(raw_rows[r][c]).strip() == ""
                                        ):
                                            raw_rows[r][c] = top_left
                    yield from Extractor._process_sheet_rows(raw_rows)

                yield (name, sheet_generator_xls())

        try:
            _check_excel_archive(file_data)
        except zipfile.BadZipFile as exc:
            if xlrd is None:
                yield ("", unreadable_workbook(exc))
                return
            try:
                workbook_xls = xlrd.open_workbook(file_contents=file_data)
            except Exception as legacy_error:
                yield ("", unreadable_workbook(legacy_error))
                return
            try:
                yield from legacy_sheets(workbook_xls)
            finally:
                workbook_xls.release_resources()
            return

        if not HAS_OPENPYXL or openpyxl is None:
            yield (
                "",
                unreadable_workbook(
                    ExtractionError("openpyxl is required to extract modern Excel workbooks.")
                ),
            )
            return

        try:
            wb = openpyxl.load_workbook(io.BytesIO(file_data), data_only=True)
        except Exception as exc:
            yield ("", unreadable_workbook(exc))
            return

        wb_raw: Any = None
        wb_closed = False
        try:
            sheet_names = [sheet_name] if sheet_name else wb.sheetnames

            for sname in sheet_names:

                def sheet_generator(name: str = sname) -> Iterator[dict[str, Any]]:
                    nonlocal wb_raw
                    if name not in wb.sheetnames:
                        logging.error(f"Sheet '{name}' not found in {filepath}")
                        return
                    ws = wb[name]
                    max_r = ws.max_row or 0
                    max_c = ws.max_column or 0
                    if max_r * max_c > MAX_EXCEL_SHEET_CELLS:
                        # Clipping columns can drop scaling and access fields.
                        raise ExtractionError(
                            f"Sheet '{name}' exceeds the maximum expanded worksheet size "
                            f"of {MAX_EXCEL_SHEET_CELLS} cells."
                        )
                    rows = [list(r) for r in ws.iter_rows(values_only=True)]
                    # Recover uncached formulas BEFORE merged_cells propagation so merged
                    # formula cells inherit the formula expression rather than None.
                    if rows and any(any(c is None for c in r) for r in rows):
                        local_raw: Any = None
                        try:
                            if wb_raw is None and openpyxl is not None:
                                loaded = openpyxl.load_workbook(
                                    io.BytesIO(file_data), data_only=False
                                )
                                if wb_closed:
                                    local_raw = loaded
                                else:
                                    wb_raw = loaded
                            raw_book = local_raw if local_raw is not None else wb_raw
                            ws_raw = raw_book[name]
                            originals = ws_raw.iter_rows(
                                max_row=max_r, max_col=len(rows[0]), values_only=True
                            )
                            for row, original in zip(rows, originals, strict=True):
                                for idx, raw_val in enumerate(original):
                                    if (
                                        row[idx] is None
                                        and isinstance(raw_val, str)
                                        and raw_val.startswith("=")
                                    ):
                                        row[idx] = raw_val
                        except (OSError, ValueError, KeyError, zipfile.BadZipFile) as exc:
                            raise ExtractionError(
                                f"Excel formula recovery failed on sheet {name!r}."
                            ) from exc
                        finally:
                            if local_raw is not None:
                                local_raw.close()

                    if hasattr(ws, "merged_cells") and ws.merged_cells:
                        for rng in list(ws.merged_cells.ranges):
                            if rng.min_row <= len(rows) and rng.min_col <= (
                                len(rows[0]) if rows else 0
                            ):
                                top_left = rows[rng.min_row - 1][rng.min_col - 1]
                                if top_left is not None:
                                    max_row_bound = min(rng.max_row, len(rows))
                                    for r_idx in range(rng.min_row - 1, max_row_bound):
                                        row_len = len(rows[r_idx])
                                        max_col_bound = min(rng.max_col, row_len)
                                        for c_idx in range(rng.min_col - 1, max_col_bound):
                                            if (
                                                rows[r_idx][c_idx] is None
                                                or str(rows[r_idx][c_idx]).strip() == ""
                                            ):
                                                rows[r_idx][c_idx] = top_left
                    yield from Extractor._process_sheet_rows(rows)

                yield (sname, sheet_generator())
        finally:
            wb_closed = True
            if wb_raw is not None:
                wb_raw.close()
            wb.close()

    def extract_from_excel(
        self,
        filepath: str,
        sheet_name: str | None = None,
    ) -> Iterator[Iterator[dict[str, Any]]]:
        """
        Extracts register tables from an Excel spreadsheet.

        Supports both modern OpenXML (.xlsx, .xlsm) workbooks via openpyxl and
        legacy binary (.xls) workbooks via xlrd.

        Yields:
            Iterator[dict[str, Any]]: Generator yielding dictionary rows for each sheet.
        """
        if not filepath.lower().endswith(".xls") and not HAS_OPENPYXL:
            logging.error("openpyxl is required for Excel extraction.")
            return iter([])
        if filepath.lower().endswith(".xls") and xlrd is None:
            logging.error("xlrd is required for legacy Excel extraction.")
            return iter([])

        return (rows for _, rows in self._iter_excel_sheets(filepath, sheet_name=sheet_name))

    def extract_from_pdf(
        self,
        filepath: str,
        pages: int | list[int | str] | str | None = None,
    ) -> Iterator[Iterator[dict[str, Any]]]:
        """
        Extracts register tables from a PDF document.

        Features:
            - Filters out metadata boxes and serial communication parameter tables.
            - Merges multiline headers across table splits.
            - Carries forward headers across consecutive page table continuations.
            - Corrects header alignment shifts between label and value columns.

        Args:
            filepath: Path to the PDF document.
            pages: Optional page numbers (1-indexed) as integer, list, or comma-separated string.

        Yields:
            Iterator[dict[str, Any]]: Generator yielding dictionary rows for each table.
        """
        plumber = pdfplumber
        if not HAS_PDFPLUMBER or plumber is None:
            logging.error("pdfplumber is required for PDF extraction.")
            return iter([])

        if not os.path.exists(filepath):
            logging.error(f"PDF file not found: {filepath}")
            return iter([])

        def pdf_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
            assert plumber is not None
            yielded_tables = 0
            try:
                pdf_stream = io.BytesIO(_read_document_data(filepath))
                with plumber.open(pdf_stream) as pdf:
                    target_pages = []
                    if len(pdf.pages) > MAX_PDF_PAGES:
                        raise ExtractionError(f"PDF page limit of {MAX_PDF_PAGES} exceeded.")
                    if pages is None:
                        target_pages = pdf.pages
                    else:
                        raw_requested = pages if isinstance(pages, list) else [pages]
                        requested: list[str | int] = []
                        if isinstance(pages, str):
                            if len(pages) > MAX_PDF_PAGES * 24:
                                raise ExtractionError("PDF page limit exceeded by selection.")
                            raw_requested = [p.strip() for p in pages.split(",") if p.strip()]

                        for item in raw_requested:
                            if len(requested) >= MAX_PDF_PAGES:
                                raise ExtractionError("PDF page limit exceeded by selection.")
                            if isinstance(item, str) and "-" in item and not item.startswith("-"):
                                parts = item.split("-")
                                if (
                                    len(parts) == 2
                                    and parts[0].strip().isdigit()
                                    and parts[1].strip().isdigit()
                                ):
                                    start_p = int(parts[0].strip())
                                    end_p = int(parts[1].strip())
                                    if abs(end_p - start_p) + 1 > MAX_PDF_PAGES - len(requested):
                                        raise ExtractionError("PDF page limit exceeded by range.")
                                    step = 1 if start_p <= end_p else -1
                                    requested.extend(range(start_p, end_p + step, step))
                                else:
                                    requested.append(item)
                            else:
                                requested.append(item)

                        for p in requested:
                            try:
                                idx = int(p) - 1
                                if 0 <= idx < len(pdf.pages):
                                    target_pages.append(pdf.pages[idx])
                                else:
                                    logging.warning(
                                        f"Page {p} is out of range (1-{len(pdf.pages)})"
                                    )
                            except (ValueError, TypeError):
                                logging.warning(f"Invalid page reference: {p}")

                    last_headers: list[str] | None = None

                    for page in target_pages:
                        tables = page.extract_tables()
                        for table in tables:
                            if not table:
                                continue

                            # Skip metadata header/footer boxes (document revision/author blocks)
                            if len(table) <= 3:
                                text_meta = " ".join(
                                    str(c) for row in table for c in row if c
                                ).lower()
                                if any(k in text_meta for k in PDF_METADATA_KEYWORDS):
                                    continue

                            # Skip serial communication / port configuration tables (2 columns)
                            if len(table[0]) <= 2:
                                text_comm = " ".join(
                                    str(c) for row in table for c in row if c
                                ).lower()
                                if any(k in text_comm for k in PDF_COMM_KEYWORDS):
                                    continue

                            # Skip mapping overview / routing tables (e.g. map_reg_start / map_reg_end)
                            header_cells = " ".join(str(c) for c in table[0] if c).lower()
                            if "map_reg_start" in header_cells and "map_reg_end" in header_cells:
                                continue

                            # Skip informational cross-reference tables (e.g. "Reference SD630 meter register from...")
                            if len(table) <= 4:
                                full_table_text = " ".join(
                                    str(c) for row in table for c in row if c
                                ).lower()
                                if (
                                    "reference" in full_table_text
                                    and "register from" in full_table_text
                                ):
                                    continue

                            def table_generator(
                                current_table: list[list[Any]] = table,
                            ) -> Iterator[dict[str, Any]]:
                                nonlocal last_headers

                                # Scan first 8 rows to find the first candidate address
                                first_addr_idx = None
                                for idx, r in enumerate(current_table[:8]):
                                    if any(
                                        c
                                        and RE_FIRST_ADDR_CANDIDATE.match(
                                            RE_CLEAN_WHITESPACE.sub("", str(c).strip())
                                        )
                                        for c in r
                                    ):
                                        first_addr_idx = idx
                                        break

                                best_idx = 0
                                best_score = 0
                                max_scan = (
                                    first_addr_idx
                                    if first_addr_idx is not None
                                    else min(4, len(current_table))
                                )
                                if max_scan > 0:
                                    for idx, r in enumerate(current_table[:max_scan]):
                                        if not r:
                                            continue
                                        non_empty_cells = [
                                            str(c).strip().lower()
                                            for c in r
                                            if c and str(c).strip()
                                        ]
                                        if (
                                            len(non_empty_cells) >= 4
                                            and len(set(non_empty_cells)) <= 2
                                        ):
                                            continue
                                        score = 0
                                        for c in r:
                                            if not c:
                                                continue
                                            c_str = str(c).lower().strip()
                                            c_clean = "".join(c_str.split())
                                            for k in MODBUS_HEADER_KEYWORDS:
                                                if k == "format" and "information" in c_str:
                                                    continue
                                                if k in c_str or k in c_clean:
                                                    score += 1
                                                    break
                                        if score > best_score:
                                            best_score = score
                                            best_idx = idx

                                cols_count = len(current_table[0])

                                if best_score >= 2:
                                    header_end = (
                                        first_addr_idx
                                        if (
                                            first_addr_idx is not None and first_addr_idx > best_idx
                                        )
                                        else best_idx + 1
                                    )
                                    combined_headers = []
                                    for c_i in range(cols_count):
                                        parts = []
                                        for r_i in range(best_idx, header_end):
                                            cell_val = current_table[r_i][c_i]
                                            if cell_val:
                                                text_cell = str(cell_val).replace("\n", " ").strip()
                                                if not (
                                                    "block" in text_cell.lower()
                                                    and "element" in text_cell.lower()
                                                ):
                                                    parts.append(text_cell)
                                        combined_headers.append(" ".join(parts).strip())
                                    data_rows = current_table[header_end:]
                                elif (
                                    last_headers
                                    and len(last_headers) == cols_count
                                    and first_addr_idx == 0
                                ):
                                    combined_headers = list(last_headers)
                                    data_rows = current_table
                                else:
                                    inferred = Extractor._infer_table_columns(current_table)
                                    if inferred:
                                        combined_headers = inferred
                                        data_rows = current_table
                                    else:
                                        combined_headers = [
                                            str(c).replace("\n", " ").strip() if c else ""
                                            for c in current_table[0]
                                        ]
                                        data_rows = current_table[1:]

                                # Header alignment shift correction
                                for c_i in range(len(combined_headers) - 1):
                                    if not combined_headers[c_i] and combined_headers[c_i + 1]:
                                        c_i_has_data = any(
                                            row[c_i] and str(row[c_i]).strip()
                                            for row in data_rows
                                            if len(row) > c_i
                                        )
                                        c_next_no_data = not any(
                                            row[c_i + 1] and str(row[c_i + 1]).strip()
                                            for row in data_rows
                                            if len(row) > c_i + 1
                                        )
                                        if c_i_has_data and c_next_no_data:
                                            combined_headers[c_i] = combined_headers[c_i + 1]
                                            combined_headers[c_i + 1] = ""
                                    # Right-shift correction: when a Name/Description header is placed over the Address column
                                    elif combined_headers[c_i] and not combined_headers[c_i + 1]:
                                        c_i_low = combined_headers[c_i].lower()
                                        if any(term in c_i_low for term in NAME_INDICATOR_TERMS):
                                            c_i_is_addr = any(
                                                row[c_i]
                                                and (
                                                    str(row[c_i]).strip().isdigit()
                                                    or RE_HEX_OR_DEC.match(
                                                        RE_CLEAN_WHITESPACE.sub(
                                                            "", str(row[c_i]).strip()
                                                        )
                                                    )
                                                    or RE_ADDR_RANGE.match(
                                                        RE_CLEAN_WHITESPACE.sub(
                                                            "", str(row[c_i]).strip()
                                                        )
                                                    )
                                                )
                                                for row in data_rows
                                                if len(row) > c_i
                                            )
                                            c_next_is_name = any(
                                                row[c_i + 1]
                                                and len(str(row[c_i + 1]).strip()) > 3
                                                and not str(row[c_i + 1]).strip().isdigit()
                                                for row in data_rows
                                                if len(row) > c_i + 1
                                            )
                                            if c_i_is_addr and c_next_is_name:
                                                combined_headers[c_i + 1] = combined_headers[c_i]
                                                combined_headers[c_i] = "Address"

                                # Ensure column names are unique to avoid key collision overwrites
                                unique_headers = []
                                counts: dict[str, int] = {}
                                for h in combined_headers:
                                    base = h if h else "col"
                                    counts[base] = counts.get(base, 0) + 1
                                    if counts[base] == 1:
                                        unique_headers.append(base)
                                    else:
                                        unique_headers.append(f"{base}_{counts[base]}")

                                if best_score >= 2:
                                    last_headers = unique_headers

                                current_active_headers = list(unique_headers)
                                for row in data_rows:
                                    if not any(row):
                                        continue
                                    if Extractor._is_secondary_header_row(row):
                                        new_headers = [
                                            str(h).replace("\n", " ").strip()
                                            if h is not None
                                            else ""
                                            for h in row
                                        ]
                                        unique_new = []
                                        c_map: dict[str, int] = {}
                                        for h in new_headers:
                                            base = h if h else "col"
                                            c_map[base] = c_map.get(base, 0) + 1
                                            unique_new.append(
                                                base
                                                if c_map[base] == 1
                                                else f"{base}_{c_map[base]}"
                                            )
                                        current_active_headers = unique_new
                                        continue

                                    row_dict = {}
                                    for i, cell in enumerate(row):
                                        if i < len(current_active_headers):
                                            row_dict[current_active_headers[i]] = (
                                                str(cell).replace("\n", " ").strip() if cell else ""
                                            )
                                    # Coalesce fragmented address columns:
                                    # If an address column exists and its value in this row is empty,
                                    # inspect adjacent unlabelled ("col", "col_2", etc.) or empty header columns for numeric address tokens.
                                    addr_col_key = None
                                    addr_col_idx = None
                                    for h_i, h_val in enumerate(current_active_headers):
                                        h_clean = RE_CLEAN_WHITESPACE.sub("", h_val.lower())
                                        if h_clean in (
                                            "address",
                                            "addr",
                                            "modbuspar.",
                                            "modbuspar",
                                            "modbusserialaddress",
                                        ) or h_val.lower() in (
                                            "address",
                                            "addr",
                                            "adresse",
                                            "modbus par.",
                                            "modbus par",
                                            "modbus serial address",
                                        ):
                                            addr_col_key = h_val
                                            addr_col_idx = h_i
                                            break

                                    if addr_col_key and addr_col_idx is not None:
                                        curr_addr = row_dict.get(addr_col_key, "").strip()
                                        if not curr_addr:
                                            for cand_idx in (addr_col_idx - 1, addr_col_idx + 1):
                                                if 0 <= cand_idx < len(row) and cand_idx < len(
                                                    current_active_headers
                                                ):
                                                    cand_hdr = current_active_headers[cand_idx]
                                                    if cand_hdr.startswith("col") or cand_hdr == "":
                                                        val_cand = (
                                                            str(row[cand_idx]).strip()
                                                            if row[cand_idx]
                                                            else ""
                                                        )
                                                        val_clean = RE_CLEAN_WHITESPACE.sub(
                                                            "", val_cand
                                                        )
                                                        if (
                                                            val_clean
                                                            and (
                                                                RE_HEX_OR_DEC.match(val_clean)
                                                                or RE_ADDR_RANGE.match(val_clean)
                                                                or any(
                                                                    ch.isdigit() for ch in val_clean
                                                                )
                                                            )
                                                            and len(val_clean) <= 25
                                                        ):
                                                            row_dict[addr_col_key] = val_cand
                                                            break
                                    # Synthesize address only when NO header matches Address synonyms
                                    # and genuine HighByte/LowByte headers are present.
                                    addr_synonyms = tuple(
                                        p
                                        for p in Extractor.COLUMN_MAPPING["Address"]
                                        if p not in Extractor.COLUMN_MAPPING["HighByte"]
                                        and p not in Extractor.COLUMN_MAPPING["LowByte"]
                                    )
                                    addr_clean_synonyms = tuple(
                                        RE_CLEAN_WHITESPACE.sub("", p) for p in addr_synonyms
                                    )
                                    has_addr_header = any(
                                        (
                                            h_low in addr_synonyms
                                            or h_clean in addr_clean_synonyms
                                            or (
                                                any(p in h_low for p in addr_synonyms)
                                                and not any(
                                                    ind in h_low for ind in NAME_INDICATOR_TERMS
                                                )
                                                and not any(
                                                    t in h_low for t in NON_ADDRESS_COLUMN_TERMS
                                                )
                                            )
                                        )
                                        for h in current_active_headers
                                        for h_low in (h.lower().strip(),)
                                        for h_clean in (RE_CLEAN_WHITESPACE.sub("", h_low),)
                                        if h_low
                                    )
                                    if not has_addr_header and not row_dict.get("Address"):
                                        excluded_hilo = (
                                            "limit",
                                            "alarm",
                                            "threshold",
                                            "range",
                                            "min",
                                            "max",
                                        )
                                        hi_patterns = Extractor.COLUMN_MAPPING["HighByte"]
                                        hi_clean = tuple(
                                            RE_CLEAN_WHITESPACE.sub("", p) for p in hi_patterns
                                        )
                                        lo_patterns = Extractor.COLUMN_MAPPING["LowByte"]
                                        lo_clean = tuple(
                                            RE_CLEAN_WHITESPACE.sub("", p) for p in lo_patterns
                                        )
                                        hi_val = None
                                        lo_val = None
                                        for k, v in list(row_dict.items()):
                                            k_low = k.lower().strip()
                                            if any(ex in k_low for ex in excluded_hilo):
                                                continue
                                            k_clean = RE_CLEAN_WHITESPACE.sub("", k_low)
                                            if k_low in hi_patterns or k_clean in hi_clean:
                                                hi_val = str(v).strip()
                                            elif k_low in lo_patterns or k_clean in lo_clean:
                                                lo_val = str(v).strip()
                                        if (
                                            hi_val
                                            and lo_val
                                            and len(hi_val) <= 2
                                            and len(lo_val) <= 2
                                            and all(c in "0123456789abcdefABCDEF" for c in hi_val)
                                            and all(c in "0123456789abcdefABCDEF" for c in lo_val)
                                        ):
                                            row_dict["Address"] = (
                                                f"0x{hi_val.zfill(2)}{lo_val.zfill(2)}"
                                            )

                                    if any(v.strip() for v in row_dict.values() if v):
                                        yield row_dict

                            yielded_tables += 1
                            yield table_generator()

                    # Fallback for text-based tables (e.g. Hukseflux documentation)
                    if yielded_tables == 0:
                        re_modbus_line = re.compile(
                            r"^(\d{1,5}|0x[0-9a-fA-F]+)\s+(\d{1,2})\s+([A-Za-z0-9_]+)\s+(.+)$"
                        )
                        text_rows = []
                        for page in target_pages:
                            text = page.extract_text()
                            if not text:
                                continue
                            for line in text.splitlines():
                                m = re_modbus_line.match(line.strip())
                                if m:
                                    addr, length, dtype, name = m.groups()
                                    text_rows.append(
                                        {
                                            "Address": addr,
                                            "Length": length,
                                            "Type": dtype,
                                            "Name": name,
                                        }
                                    )
                        if text_rows:

                            def text_table_generator(
                                rows: list[dict[str, Any]] = text_rows,
                            ) -> Iterator[dict[str, Any]]:
                                yield from rows

                            yielded_tables += 1
                            yield text_table_generator()

            except ExtractionError:
                raise
            except (OSError, *_pdf_errors()) as e:  # type: ignore[misc]
                logging.error(
                    f"File IO Error or PDF Syntax Error extracting from PDF {filepath}: {e}"
                )
                if yielded_tables:
                    raise ExtractionError(f"PDF extraction failed in {filepath}: {e}") from e
            except (ValueError, TypeError, IndexError) as e:
                logging.error(f"Error extracting from PDF {filepath}: {e}")
                if yielded_tables:
                    raise ExtractionError(f"PDF extraction failed in {filepath}: {e}") from e

        return pdf_tables_generator()

    def extract_from_csv(self, filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
        """
        Extracts register tables from delimited CSV or TSV files.

        Auto-detects UTF-16, UTF-8-sig, or CP1252 character encodings and sniffs delimiters.
        Directly identifies already-formatted WebdynSunPM definition files.

        Args:
            filepath: Path to the CSV file.

        Yields:
            Iterator[dict[str, Any]]: Generator yielding dictionary rows.
        """

        def csv_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
            def csv_table_generator() -> Iterator[dict[str, Any]]:
                try:
                    raw_bytes = _read_document_data(filepath)

                    if raw_bytes.startswith((b"\xff\xfe", b"\xfe\xff")):
                        encoding = "utf-16"
                    elif raw_bytes.startswith(b"\xef\xbb\xbf"):
                        encoding = "utf-8-sig"
                    else:
                        try:
                            raw_bytes.decode("utf-8")
                            encoding = "utf-8-sig"
                        except UnicodeDecodeError:
                            encoding = "cp1252"

                    # Never replace undecodable bytes in a register name or value.
                    text = raw_bytes.decode(encoding)
                    if "\x00" in text:
                        raise csv.Error("NUL characters are not valid in register CSV input.")
                    if not text:
                        return

                    f_io = io.StringIO(text, newline="")
                    first_line = f_io.readline(4096)
                    f_io.seek(0)
                    first_cell = first_line.partition(";")[0].strip().strip('"')
                    if (
                        first_cell
                        and ";" in first_line
                        and Generator.normalize_protocol(first_cell) == "Modbus"
                    ):
                        webdyn_headers = [
                            "Index",
                            "RegisterType",
                            "Address",
                            "Type",
                            "Info4",
                            "Name",
                            "Tag",
                            "Factor",
                            "Offset",
                            "Unit",
                            "Action",
                        ]
                        reader = csv.reader(f_io, delimiter=";", strict=True)
                        if len(next(reader)) != len(webdyn_headers):
                            raise csv.Error("Webdyn header must contain 11 fields.")
                        for row in reader:
                            if not any(cell.strip() for cell in row):
                                continue
                            if len(row) != len(webdyn_headers):
                                raise csv.Error(
                                    f"Webdyn row {reader.line_num} must contain 11 fields."
                                )
                            yield dict(zip(webdyn_headers, [c.strip() for c in row], strict=True))
                        return

                    snippet = text[:2048]
                    try:
                        dialect = csv.Sniffer().sniff(snippet, delimiters=";,\t")
                        delimiter = dialect.delimiter
                    except csv.Error:
                        delimiter = ","
                        for d in (";", ",", "\t"):
                            if d in snippet:
                                delimiter = d
                                break

                    dict_reader = csv.DictReader(f_io, delimiter=delimiter, strict=True)
                    fields = [
                        k.strip().casefold() for k in (dict_reader.fieldnames or []) if k.strip()
                    ]
                    if len(fields) != len(set(fields)):
                        seen_headers: set[str] = set()
                        headers = list(dict_reader.fieldnames or [])
                        for index, header in enumerate(headers):
                            key = header.strip().casefold()
                            if key and key in seen_headers:
                                if key != "description":
                                    raise csv.Error("Duplicate CSV header fields are ambiguous.")
                                # Keep the first label and preserve secondary descriptions separately.
                                alias = f"Description ({index + 1})"
                                if alias.casefold() in fields:
                                    raise csv.Error("Duplicate description alias.")
                                headers[index] = alias
                                self._report(
                                    1,
                                    "DUPLICATE_DESCRIPTION",
                                    "Description",
                                    f"Retained column {index + 1} as {alias}",
                                )
                            seen_headers.add(key)
                        dict_reader.fieldnames = headers
                    for d_row in dict_reader:
                        row_has_data = any(
                            (v.strip() if isinstance(v, str) else any(str(x).strip() for x in v))
                            for k, v in d_row.items()
                            if k is not None and v is not None
                        )
                        if row_has_data:
                            if any(k and k.strip() and v is None for k, v in d_row.items()):
                                raise csv.Error(
                                    f"Missing field in CSV record ending on line {dict_reader.line_num}."
                                )
                            yield {str(k): v for k, v in d_row.items() if k is not None}
                except OSError as e:
                    logging.error(f"File IO Error extracting from CSV {filepath}: {e}")
                except csv.Error as e:
                    logging.error(f"CSV Parsing Error in {filepath}: {e}")
                    raise ExtractionError(f"CSV parsing failed in {filepath}: {e}") from e
                except UnicodeError as e:
                    logging.error(f"Encoding Error extracting from CSV {filepath}: {e}")
                    raise ExtractionError(f"CSV decoding failed in {filepath}: {e}") from e
                except (ValueError, TypeError, AttributeError) as e:
                    logging.error(f"Unexpected error extracting from CSV {filepath}: {e}")
                    raise ExtractionError(f"CSV extraction failed in {filepath}: {e}") from e

            yield csv_table_generator()

        return csv_tables_generator()

    def extract_from_xml(self, filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
        """
        Extracts register tables from XML documentation using defusedxml.

        Safely parses XML documents without entity expansion or external resource fetching.

        Args:
            filepath: Path to the XML file.

        Yields:
            Iterator[dict[str, Any]]: Generator yielding dictionary rows.
        """
        if not HAS_DEFUSEDXML:
            logging.error("defusedxml is required for secure XML parsing.")
            return iter([])

        def xml_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
            if not os.path.exists(filepath):

                def missing_xml_gen() -> Iterator[dict[str, Any]]:
                    logging.error(f"XML file not found: {filepath}")
                    yield from ()

                yield missing_xml_gen()
                return

            def xml_generator() -> Iterator[dict[str, Any]]:
                try:
                    tree = ET.parse(io.BytesIO(_read_document_data(filepath)), forbid_dtd=True)
                    root = tree.getroot()

                    seen = set()
                    for elem in root.iter():
                        row = {}
                        fields: dict[str, str] = {}
                        for child in elem:
                            if len(child) == 0 and child.text:
                                value = child.text.strip()
                                key = child.tag.rsplit("}", 1)[-1].casefold()
                                field = _JSON_FIELDS.get(key)
                                if field and fields.setdefault(field, value) != value:
                                    raise ExtractionError(f"Conflicting XML fields for {field}.")
                                row[child.tag] = value
                        if len(row) >= 2:
                            js = json.dumps(row, sort_keys=True)
                            if js not in seen:
                                seen.add(js)
                                yield row
                except SECURITY_EXCEPTIONS as e:
                    logging.error(f"Security error parsing XML {filepath}: {e}")
                    raise
                except XML_PARSE_ERRORS + (OSError,) as e:
                    logging.error(
                        f"File IO Error or Parsing Error extracting from XML {filepath}: {e}"
                    )
                except (ValueError, TypeError) as e:
                    logging.error(f"Error extracting from XML {filepath}: {e}")

            yield xml_generator()

        return xml_tables_generator()

    def extract_from_json(self, filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
        """
        Extracts register tables from Modbus device JSON specification files.

        Supports standard schemas with 'holding_registers', 'input_registers',
        'coils', 'discrete_inputs', or flat 'registers' lists.

        Args:
            filepath: Path to the JSON file.

        Yields:
            Iterator[dict[str, Any]]: Generator yielding dictionary rows.
        """

        def json_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
            if not os.path.exists(filepath):

                def missing_json_gen() -> Iterator[dict[str, Any]]:
                    logging.error(f"JSON file not found: {filepath}")
                    yield from ()

                yield missing_json_gen()
                return

            def json_generator() -> Iterator[dict[str, Any]]:
                try:
                    data = json.loads(
                        _read_document_data(filepath).decode("utf-8-sig"),
                        object_pairs_hook=_unique_json_fields,
                        parse_float=_json_float,
                    )

                    section_map = [
                        ("holding_registers", "3"),
                        ("input_registers", "4"),
                        ("coils", "1"),
                        ("discrete_inputs", "2"),
                    ]
                    if isinstance(data, dict):
                        if data.get("registers") and any(data.get(k) for k, _ in section_map):
                            raise ExtractionError("Cannot mix flat registers and named banks")
                        found_section = False
                        for section_key, fc_code in section_map:
                            regs = data.get(section_key, [])
                            if not isinstance(regs, list):
                                raise ExtractionError(
                                    f"Expected a list in JSON field {section_key}."
                                )
                            if regs:
                                found_section = True
                                for item in regs:
                                    yield _json_register(item, fc_code)
                        if found_section:
                            return
                        data = data.get("registers", [])
                    if not isinstance(data, list):
                        raise ExtractionError("Expected a JSON register list.")
                    for item in data:
                        yield _json_register(item, None)
                except OSError as e:
                    logging.error(f"File IO Error extracting from JSON {filepath}: {e}")
                    raise ExtractionError(f"JSON reading failed in {filepath}: {e}") from e
                except (ValueError, RecursionError) as e:
                    logging.error(f"JSON Parsing Error in {filepath}: {e}")
                    raise ExtractionError(f"JSON parsing failed in {filepath}: {e}") from e

            yield json_generator()

        return json_tables_generator()

    def _normalize_scaling(self, row: dict[str, Any], line: int) -> None:
        """Validate raw scaling inputs before resolving multiplier and divisor precedence."""
        if str(row.get("Gain", "")).strip().casefold() == "n/a":
            self._report(line, "NOT_APPLICABLE", "Gain", "No gain specified for this register")
            row["Gain"] = ""
        values: dict[str, float] = {}
        for field in ("Gain", "Offset", "ScaleFactor", "Factor"):
            raw = row.get(field)
            if raw is None or not str(raw).strip():
                continue
            parsed = Generator._parse_numeric(raw, default=math.nan)
            try:
                if isinstance(raw, bool) or not math.isfinite(parsed):
                    raise ValueError("Invalid numeric value")
                if parsed == 0:
                    # Check underflow and non-finite denominators before zero can be
                    # interpreted as a literal multiplier or a neutral exponent.
                    Generator._calculate_coefficients(str(raw), "", "", reject_invalid=True)
                if field == "Gain" and (not parsed or not math.isfinite(1.0 / parsed)):
                    raise ValueError("Invalid gain divisor")
            except ValueError as exc:
                self._report(line, "INVALID_SCALING", field, str(exc))
                raise ExtractionError(f"Invalid {field} at row {line}") from exc
            values[field] = parsed

        if "Factor" in values:
            row["Factor"] = str(values["Factor"])
        elif "Gain" in values:
            row["Factor"] = str(1.0 / values["Gain"])
        elif "ScaleFactor" in values:
            scale = values["ScaleFactor"]
            token = str(row["ScaleFactor"]).strip()
            if (
                -6 <= scale <= 6
                and float(scale).is_integer()
                and not any(c in token for c in ".,/")
            ):
                row["Factor"] = str(10.0 ** int(scale))
            elif scale and math.isfinite(1.0 / scale):
                row["Factor"] = str(1.0 / scale)
            elif scale == 0:
                row["Factor"] = "1.0"
            else:
                self._report(line, "INVALID_SCALING", "ScaleFactor", "Invalid scale divisor")
                raise ExtractionError(f"Invalid ScaleFactor at row {line}")
            row["ScaleFactor"] = "0"

    def map_and_clean(
        self,
        tables: Iterable[Iterable[dict[str, Any]]] | None,
        address_offset: int = 0,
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
                    str(col)
                    for r in buffer
                    for col in r
                    if col is not None and str(col).strip() != ""
                )
            )
            if len(all_keys) > MAX_HEADER_COLUMNS:
                raise ExtractionError(f"Table exceeds {MAX_HEADER_COLUMNS} column headings.")

            col_map = {}
            used_src_cols = set()

            # Apply explicit user mapping first
            for target, source in self.mapping.items():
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
                patterns = self.COLUMN_MAPPING.get(target, [target.lower()])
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
                patterns = self.COLUMN_MAPPING.get(target, [target.lower()])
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

                    if any(p in src_low for p in patterns) or any(
                        cp in src_clean for cp in clean_patterns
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
                patterns = self.COLUMN_MAPPING.get(target, [target.lower()])
                best_source = None
                best_score = 0.0
                for src_col in all_keys:
                    if src_col in used_src_cols:
                        continue
                    score = self._fuzzy_header_score(str(src_col), patterns)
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
                    if self.diagnostics is not None:
                        for _ in itertools.chain(buffer, iterator):
                            line += 1
                            self._report(
                                line, "row_skipped", "Address", "No address column in table."
                            )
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
                    if field in r and field not in self.mapping and field not in col_map:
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
                if not addr_val or addr_val.casefold().startswith(
                    ("function", "fonction", "code fonction", "fc", "modbus addr")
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
                        self._report(
                            line, "INVALID_ADDRESS", "Address", "Ambiguous comma in address"
                        )
                        raise ExtractionError(f"Ambiguous register address at row {line}")
                    compact_addr = compact_addr.replace(",", "")
                    addr_val = compact_addr
                clean_num = compact_addr

                if clean_num.endswith(".0"):
                    clean_num = clean_num[:-2]
                    compact_addr = compact_addr[:-2]
                if clean_num.isdigit() or (
                    clean_num.lower().startswith("0x") and clean_num[2:].isalnum()
                ):
                    addr_val = compact_addr

                # Filter out banner/text sentences mistakenly mapped to Address
                if (
                    not (
                        clean_num.isdigit()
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
                            and any(c.isdigit() for c in clean_num)
                            and len(clean_num) < 25
                        )
                    )
                    or len(clean_num) > 25
                ):
                    return None

                sbit = str(r.get(col_map.get("StartBit", ""), "")).strip()
                slen = str(r.get(col_map.get("Length", ""), "")).strip()
                compact_slen = RE_CLEAN_WHITESPACE.sub("", slen)
                if compact_slen.isdigit():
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
                    self._report(
                        line,
                        "ADDRESS_OFFSET",
                        "Address",
                        f"{addr} shifted by {address_offset} to {new_row['Address']}",
                    )

                self._normalize_scaling(new_row, line)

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
                    assigned_tags.add(raw_tag)
                elif var_name:
                    inferred_tag = infer_webdyn_tag(var_name)
                    if inferred_tag and inferred_tag not in assigned_tags:
                        new_row["Tag"] = inferred_tag
                        assigned_tags.add(inferred_tag)

                # Fallback to ReadWrite column or learned Action code
                if new_row.get("Action") in (None, ""):
                    rw_str = str(new_row.get("ReadWrite") or "").strip()
                    n_low = var_name.lower()
                    if "reserve" in n_low or n_low in ("res", "res.", "nc", "padding", "dummy"):
                        new_row["Action"] = "0"
                        self._report(line, "reserved", "Action", "Reserved entry disabled.")
                    elif rw_str:
                        new_row["Action"] = rw_str
                    elif var_name:
                        fc_val = str(new_row.get("RegisterType") or "4").strip()
                        new_row["Action"] = infer_action_code(var_name, fc=fc_val, rw_field=rw_str)

                register_type = new_row.get("RegisterType")
                code_token = str(register_type).strip().casefold()
                if isinstance(register_type, bool) or (
                    (
                        isinstance(register_type, (int, float))
                        or re.fullmatch(r"(?:fc|0x)?[0-9]+", code_token)
                    )
                    and code_token not in _CODE_ALIASES
                ):
                    self._report(line, "INVALID_FC", "RegisterType", "Invalid function code")
                    raise ExtractionError(f"Invalid function code at row {line}")
                if register_type is None or not code_token:
                    new_row["RegisterType"] = current_section_reg_type or "Holding Register"

                last_emitted_addr = addr_val
                return new_row

            for row in itertools.chain(buffer, iterator):
                line += 1
                processed = process_row(row, line)
                if self.diagnostics is not None:
                    if not processed:
                        self._report(
                            line,
                            "row_skipped",
                            "Address",
                            "Invalid address, repeated header or empty record.",
                        )
                    else:
                        for field, value in processed.items():
                            source = row.get(col_map.get(field, field))
                            if value is not None and str(source) != str(value):
                                self._report(
                                    line, "normalized", field, f"{field} normalized or inferred."
                                )
                if processed:
                    yield processed


def main() -> None:
    """Command-line entrypoint for the standalone extractor script."""
    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
    parser = argparse.ArgumentParser(description="Extract register information from documentation.")
    parser.add_argument(
        "input_file", help="Path to input document (PDF, Excel, CSV, TSV, delimited TXT, XML, JSON)"
    )
    parser.add_argument("-o", "--output", help="Output simplified CSV destination")
    parser.add_argument("--mapping", help="Path to JSON column mapping file")
    parser.add_argument("--sheet", help="Target Excel sheet name")
    parser.add_argument("--pages", help="Target PDF page numbers (e.g. 1,2,5-8)")
    parser.add_argument(
        "--address-offset",
        type=int,
        default=0,
        help="Global address offset shift",
    )
    args = parser.parse_args()

    if args.output and paths_refer_to_same_file(args.input_file, args.output):
        logging.error("The output file must differ from the source file.")
        sys.exit(1)

    mapping: dict[str, Any] = {}
    if args.mapping:
        with open(args.mapping, encoding="utf-8") as f:
            loaded_mapping = json.load(f)
        if not isinstance(loaded_mapping, dict):
            logging.error("Mapping file must contain a JSON object.")
            sys.exit(1)
        mapping = loaded_mapping
    extractor = Extractor(mapping)
    ext = os.path.splitext(args.input_file)[1].lower()
    pages = args.pages

    if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        raw = extractor.extract_from_excel(args.input_file, args.sheet)
    elif ext == ".pdf":
        raw = extractor.extract_from_pdf(args.input_file, pages)
    elif ext in {".csv", ".txt", ".tsv"}:
        raw = extractor.extract_from_csv(args.input_file)
    elif ext == ".json":
        raw = extractor.extract_from_json(args.input_file)
    elif ext == ".xml":
        raw = extractor.extract_from_xml(args.input_file)
    else:
        logging.error(f"Unsupported extension: {ext}")
        sys.exit(1)

    mapped = list(extractor.map_and_clean(raw, args.address_offset))

    fieldnames = [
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
    sanitized_rows = [
        {key: Generator.sanitize_csv_field(row.get(key, "")) for key in fieldnames}
        for row in mapped
    ]

    output_context = staged_text_output(args.output) if args.output else nullcontext(sys.stdout)
    with output_context as out:
        writer = csv.DictWriter(
            out,
            fieldnames=fieldnames,
            extrasaction="ignore",
        )
        writer.writeheader()
        writer.writerows(sanitized_rows)


if __name__ == "__main__":
    main()
