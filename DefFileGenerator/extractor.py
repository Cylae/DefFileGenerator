#!/usr/bin/env python3
"""
Format-Agnostic Modbus Register Extractor Module.

This module provides high-throughput, memory-bounded extraction of tabular Modbus
register maps from manufacturer documentation in diverse formats:
    - Microsoft Excel (.xlsx, .xlsm, .xltx, .xltm) via openpyxl
    - Adobe PDF (.pdf) via pdfplumber
    - Delimited text (.csv, .tsv) via Python csv module and sniffer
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
import io
import itertools
import json
import logging
import os
import re
import sys
import zipfile
from collections.abc import Iterable, Iterator, Sequence
from contextlib import nullcontext
from typing import Any, ClassVar

try:
    import xlrd  # type: ignore[import-untyped]
except ImportError:
    xlrd = None

# Named logger for this module
logger = logging.getLogger("DefFileGenerator.extractor")

# Bound the rectangular traversal induced by worksheet dimensions, including
# sparse sheets whose last formatted cell is far beyond their register table.
MAX_EXCEL_SHEET_CELLS = 2_000_000
MAX_EXCEL_ARCHIVE_BYTES = 128 * 1024 * 1024
MAX_EXCEL_ARCHIVE_MEMBER_BYTES = 64 * 1024 * 1024


class ExtractionError(RuntimeError):
    """Input parsing or resource limits prevented complete register extraction."""


# -----------------------------------------------------------------------------
# Optional Dependencies and Safe Parser Fallbacks
# -----------------------------------------------------------------------------

try:
    import openpyxl

    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False
    openpyxl = None

PDF_ERRORS: tuple[type[BaseException], ...]
try:
    import pdfplumber

    HAS_PDFPLUMBER = True
    try:
        from pdfminer.pdfparser import PDFSyntaxError
        from pdfplumber.utils.exceptions import PdfminerException

        PDF_ERRORS = (PDFSyntaxError, PdfminerException)
    except ImportError:
        PDF_ERRORS = (Exception,)
except ImportError:
    pdfplumber = None  # type: ignore[assignment]
    HAS_PDFPLUMBER = False
    PDF_ERRORS = (Exception,)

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
    from DefFileGenerator.def_gen import Generator, peek_generator
    from DefFileGenerator.io_utils import staged_text_output
    from DefFileGenerator.knowledge_miner import (
        infer_action_code,
        infer_webdyn_tag,
        parse_function_code_from_text,
    )
except ImportError:
    from .def_gen import Generator, peek_generator  # type: ignore[no-redef]
    from .io_utils import staged_text_output  # type: ignore[no-redef]
    from .knowledge_miner import (  # type: ignore[no-redef]
        infer_action_code,
        infer_webdyn_tag,
        parse_function_code_from_text,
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
    r"^(0x[0-9a-fA-F]+|[0-9a-fA-F]+h?|\d{1,5})([,\s\-\u2013\u2014~./]+(0x[0-9a-fA-F]+|[0-9a-fA-F]+h?|\d{1,5}))*$",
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


# -----------------------------------------------------------------------------
# Extractor Class
# -----------------------------------------------------------------------------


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
        if len(source_compact) < 4:
            return 0.0

        candidates = (source_compact, source_compact[::-1])
        best_score = 0.0
        for pattern in patterns:
            pattern_compact = RE_HEADER_ALNUM.sub("", pattern.lower())
            if len(pattern_compact) < 4:
                continue
            for candidate in candidates:
                if pattern_compact in candidate:
                    best_score = max(best_score, len(pattern_compact) / len(candidate))
                best_score = max(
                    best_score,
                    difflib.SequenceMatcher(None, candidate, pattern_compact).ratio(),
                )
        return best_score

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
    def _evaluate_formula_cell(val: Any, prev_val: Any = None) -> Any:
        """
        Evaluates simple formulas embedded in spreadsheet cells (e.g. from openpyxl without cached values).
        Supports:
            - HEX2DEC formulas: =HEX2DEC("7530") -> 30000
            - Constant arithmetic: =40001+1 -> 40002
            - Relative row arithmetic: =A2+1 -> prev_val + 1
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
        m_rel = re.match(r"^[A-Za-z]+(\d+)\s*([+-])\s*(\d+)$", expr)
        if m_rel and prev_val is not None:
            try:
                base = int(str(prev_val).strip(), 0)
                delta = int(m_rel.group(3))
                return base + delta if m_rel.group(2) == "+" else base - delta
            except (ValueError, TypeError):
                pass
        m_arith = re.match(r"^(\d+)\s*([+-])\s*(\d+)$", expr)
        if m_arith:
            base = int(m_arith.group(1))
            delta = int(m_arith.group(3))
            return base + delta if m_arith.group(2) == "+" else base - delta
        m_str = re.match(r"^[\"'](.*)[\"']$", expr)
        if m_str:
            return m_str.group(1)
        return expr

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
        for r_idx, r in enumerate(rows):
            new_r: list[Any] = []
            for c_idx, c in enumerate(r):
                prev_c = (
                    evaluated_rows[r_idx - 1][c_idx]
                    if r_idx > 0 and c_idx < len(evaluated_rows[r_idx - 1])
                    else None
                )
                c_eval = Extractor._evaluate_formula_cell(c, prev_c)
                if isinstance(c_eval, float) and c_eval.is_integer():
                    new_r.append(int(c_eval))
                else:
                    new_r.append(c_eval)
            evaluated_rows.append(new_r)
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
            pre_non_empty = [c for c in pre_row if c is not None and str(c).strip()]
            if pre_non_empty:
                pre_text = " ".join(str(c) for c in pre_non_empty)
                fc_code = parse_function_code_from_text(pre_text)
                if (
                    "function code" in pre_text.lower()
                    or "code fonction" in pre_text.lower()
                    or "fc" in pre_text.lower()
                    or "registre" in pre_text.lower()
                    or "register" in pre_text.lower()
                ):
                    if fc_code == "1":
                        current_reg_type = "Coil"
                    elif fc_code == "2":
                        current_reg_type = "Discrete Input"
                    elif fc_code == "4":
                        current_reg_type = "Input Register"
                    elif fc_code == "3":
                        current_reg_type = "Holding Register"

        for row in data_rows:
            if not any(cell is not None and str(cell).strip() for cell in row):
                continue
            row_non_empty = [c for c in row if c is not None and str(c).strip()]
            # Check if this row is a section banner (e.g. Function Code 0x04 / 0x03)
            if len(row_non_empty) <= 2:
                row_text = " ".join(str(c) for c in row_non_empty)
                fc_code = parse_function_code_from_text(row_text)
                if (
                    "function code" in row_text.lower()
                    or "registre" in row_text.lower()
                    or "register" in row_text.lower()
                ):
                    if fc_code == "1":
                        current_reg_type = "Coil"
                    elif fc_code == "2":
                        current_reg_type = "Discrete Input"
                    elif fc_code == "4":
                        current_reg_type = "Input Register"
                    elif fc_code == "3":
                        current_reg_type = "Holding Register"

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
            if current_reg_type and not row_dict.get("RegisterType"):
                row_dict["RegisterType"] = current_reg_type
            yield row_dict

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

        def excel_sheets_generator() -> Iterator[Iterator[dict[str, Any]]]:
            if not os.path.exists(filepath):

                def missing_file_gen():
                    logging.error(f"Excel file not found: {filepath}")
                    yield from ()

                yield missing_file_gen()
                return

            # Support legacy Excel format (.xls) via xlrd
            if filepath.lower().endswith(".xls") and not zipfile.is_zipfile(filepath):
                if xlrd is None:
                    raise ExtractionError(
                        "Legacy Excel format (.xls) requires 'xlrd' to be installed."
                    )
                try:
                    wb_xls = xlrd.open_workbook(filepath)
                except Exception as exc:

                    def io_err_gen_xls(e=exc):
                        logging.error(f"File IO Error extracting from Excel {filepath}: {e}")
                        yield from ()

                    yield io_err_gen_xls()
                    return

                sheet_names = [sheet_name] if sheet_name else wb_xls.sheet_names()
                for sname in sheet_names:

                    def sheet_generator_xls(name=sname) -> Iterator[dict[str, Any]]:
                        if name not in wb_xls.sheet_names():
                            logging.error(f"Sheet '{name}' not found in {filepath}")
                            return
                        ws = wb_xls.sheet_by_name(name)
                        effective_cols = min(ws.ncols, 100)
                        if ws.nrows * effective_cols > MAX_EXCEL_SHEET_CELLS:
                            raise ExtractionError(
                                f"Sheet '{name}' exceeds the maximum expanded worksheet size "
                                f"of {MAX_EXCEL_SHEET_CELLS} cells."
                            )
                        raw_rows = [
                            [ws.cell_value(r, c) for c in range(effective_cols)]
                            for r in range(ws.nrows)
                        ]
                        if hasattr(ws, "merged_cells") and ws.merged_cells:
                            for rlow, rhigh, clow, chigh in ws.merged_cells:
                                if rlow < len(raw_rows) and clow < (
                                    len(raw_rows[0]) if raw_rows else 0
                                ):
                                    top_left = raw_rows[rlow][clow]
                                    if top_left is not None:
                                        for r in range(rlow, min(rhigh, len(raw_rows))):
                                            for c in range(clow, min(chigh, len(raw_rows[r]))):
                                                if (
                                                    raw_rows[r][c] is None
                                                    or str(raw_rows[r][c]).strip() == ""
                                                ):
                                                    raw_rows[r][c] = top_left
                        yield from Extractor._process_sheet_rows(raw_rows)

                    yield sheet_generator_xls()
                return

            try:
                with open(filepath, "rb") as f:
                    file_data = f.read()
                # Inspect ZIP metadata before openpyxl expands workbook members.
                with zipfile.ZipFile(io.BytesIO(file_data)) as archive:
                    members = archive.infolist()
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
                wb = openpyxl.load_workbook(io.BytesIO(file_data), data_only=True)
            except ExtractionError:
                raise
            except (OSError, zipfile.BadZipFile, Exception) as exc:
                # If BadZipFile occurs and file might be a legacy .xls or BIFF file
                if xlrd is not None:
                    try:
                        wb_xls = xlrd.open_workbook(filepath)
                        sheet_names = [sheet_name] if sheet_name else wb_xls.sheet_names()
                        for sname in sheet_names:

                            def sheet_fallback_xls(name=sname) -> Iterator[dict[str, Any]]:
                                ws = wb_xls.sheet_by_name(name)
                                raw_rows = [
                                    [ws.cell_value(r, c) for c in range(ws.ncols)]
                                    for r in range(ws.nrows)
                                ]
                                if hasattr(ws, "merged_cells") and ws.merged_cells:
                                    for rlow, rhigh, clow, chigh in ws.merged_cells:
                                        if rlow < len(raw_rows) and clow < (
                                            len(raw_rows[0]) if raw_rows else 0
                                        ):
                                            top_left = raw_rows[rlow][clow]
                                            if top_left is not None:
                                                for r in range(rlow, min(rhigh, len(raw_rows))):
                                                    for c in range(
                                                        clow, min(chigh, len(raw_rows[r]))
                                                    ):
                                                        if (
                                                            raw_rows[r][c] is None
                                                            or str(raw_rows[r][c]).strip() == ""
                                                        ):
                                                            raw_rows[r][c] = top_left
                                yield from Extractor._process_sheet_rows(raw_rows)

                            yield sheet_fallback_xls()
                        return
                    except Exception:
                        pass

                def io_err_gen(e=exc):
                    logging.error(f"File IO Error extracting from Excel {filepath}: {e}")
                    yield from ()

                yield io_err_gen()
                return

            sheet_names = [sheet_name] if sheet_name else wb.sheetnames

            for sname in sheet_names:

                def sheet_generator(name=sname) -> Iterator[dict[str, Any]]:
                    if name not in wb.sheetnames:
                        logging.error(f"Sheet '{name}' not found in {filepath}")
                        return
                    ws = wb[name]
                    max_r = ws.max_row or 0
                    max_c = ws.max_column or 0
                    if max_r * max_c > MAX_EXCEL_SHEET_CELLS:
                        effective_cols = min(max_c, 100)
                        if max_r * effective_cols > MAX_EXCEL_SHEET_CELLS:
                            raise ExtractionError(
                                f"Sheet '{name}' exceeds the maximum expanded worksheet size "
                                f"of {MAX_EXCEL_SHEET_CELLS} cells."
                            )
                        rows = [
                            list(r) for r in ws.iter_rows(max_col=effective_cols, values_only=True)
                        ]
                    else:
                        rows = [list(r) for r in ws.iter_rows(values_only=True)]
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
                    # If any cells are None, check if raw workbook has unevaluated formulas
                    if any(any(c is None for c in r) for r in rows):
                        try:
                            wb_raw = openpyxl.load_workbook(io.BytesIO(file_data), data_only=False)
                            if name in wb_raw.sheetnames:
                                ws_raw = wb_raw[name]
                                if max_r * max_c > MAX_EXCEL_SHEET_CELLS:
                                    rows_raw = list(
                                        ws_raw.iter_rows(max_col=effective_cols, values_only=True)
                                    )
                                else:
                                    rows_raw = list(ws_raw.iter_rows(values_only=True))
                                for r_idx in range(min(len(rows), len(rows_raw))):
                                    for c_idx in range(min(len(rows[r_idx]), len(rows_raw[r_idx]))):
                                        if rows[r_idx][c_idx] is None:
                                            raw_val = rows_raw[r_idx][c_idx]
                                            if isinstance(raw_val, str) and raw_val.startswith("="):
                                                rows[r_idx][c_idx] = raw_val
                            wb_raw.close()
                        except Exception:
                            pass
                    yield from Extractor._process_sheet_rows(rows)

                yield sheet_generator()

        return excel_sheets_generator()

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
        if not HAS_PDFPLUMBER:
            logging.error("pdfplumber is required for PDF extraction.")
            return iter([])

        if not os.path.exists(filepath):
            logging.error(f"PDF file not found: {filepath}")
            return iter([])

        def pdf_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
            yielded_tables = 0
            try:
                with open(filepath, "rb") as f:
                    file_data = f.read()
                pdf_stream = io.BytesIO(file_data)
                with pdfplumber.open(pdf_stream) as pdf:
                    target_pages = []
                    if pages is None:
                        target_pages = pdf.pages
                    else:
                        raw_requested = pages if isinstance(pages, list) else [pages]
                        requested: list[str | int] = []
                        if isinstance(pages, str):
                            raw_requested = [p.strip() for p in pages.split(",") if p.strip()]

                        for item in raw_requested:
                            if isinstance(item, str) and "-" in item and not item.startswith("-"):
                                parts = item.split("-")
                                if (
                                    len(parts) == 2
                                    and parts[0].strip().isdigit()
                                    and parts[1].strip().isdigit()
                                ):
                                    start_p = int(parts[0].strip())
                                    end_p = int(parts[1].strip())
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
                                current_table=table,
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
                                    # Synthesize address if high/low byte columns exist
                                    if not row_dict.get("Address"):
                                        hi_val = None
                                        lo_val = None
                                        for k, v in list(row_dict.items()):
                                            k_low = k.lower()
                                            if "high" in k_low:
                                                hi_val = str(v).strip()
                                            elif "low" in k_low:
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

                            def text_table_generator(rows=text_rows) -> Iterator[dict[str, Any]]:
                                yield from rows

                            yielded_tables += 1
                            yield text_table_generator()

            except (OSError, *PDF_ERRORS) as e:  # type: ignore[misc]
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
                    with open(filepath, "rb") as f:
                        raw_bytes = f.read()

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

                    # A BOM declares a Unicode encoding; replacing malformed code
                    # units could corrupt a final record while retaining earlier rows.
                    text = raw_bytes.decode(
                        encoding, errors="replace" if encoding == "cp1252" else "strict"
                    )
                    if "\x00" in text:
                        raise csv.Error("NUL characters are not valid in register CSV input.")
                    lines = text.splitlines()
                    if not lines:
                        return

                    first_line = lines[0].strip()
                    first_parts = [p.strip() for p in first_line.split(";")]
                    if len(first_parts) >= 4 and first_parts[0].lower().startswith("modbus"):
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
                        reader = csv.reader(lines[1:], delimiter=";")
                        for row in reader:
                            if len(row) >= 11 and any(cell.strip() for cell in row):
                                yield dict(
                                    zip(webdyn_headers, [c.strip() for c in row], strict=False)
                                )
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

                    f_io = io.StringIO(text)
                    dict_reader = csv.DictReader(f_io, delimiter=delimiter)
                    for d_row in dict_reader:
                        row_has_data = any(
                            (v.strip() if isinstance(v, str) else any(str(x).strip() for x in v))
                            for k, v in d_row.items()
                            if k is not None and v is not None
                        )
                        if row_has_data:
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

                def missing_xml_gen():
                    logging.error(f"XML file not found: {filepath}")
                    yield from ()

                yield missing_xml_gen()
                return

            def xml_generator() -> Iterator[dict[str, Any]]:
                try:
                    with open(filepath, "rb") as f:
                        tree = ET.parse(f, forbid_dtd=True)
                        root = tree.getroot()

                    seen = set()
                    for elem in root.iter():
                        row = {}
                        for child in elem:
                            if len(child) == 0 and child.text:
                                row[child.tag] = child.text.strip()
                        if len(row) >= 2:
                            js = json.dumps(row, sort_keys=True)
                            if js not in seen:
                                seen.add(js)
                                yield row
                except SECURITY_EXCEPTIONS as e:
                    logging.error(f"Security error parsing XML {filepath}: {e}")
                    raise
                except (OSError, *XML_PARSE_ERRORS) as e:  # type: ignore[misc]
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

                def missing_json_gen():
                    logging.error(f"JSON file not found: {filepath}")
                    yield from ()

                yield missing_json_gen()
                return

            def json_generator() -> Iterator[dict[str, Any]]:
                try:
                    with open(filepath, encoding="utf-8") as f:
                        data = json.load(f)

                    section_map = [
                        ("holding_registers", "3"),
                        ("input_registers", "4"),
                        ("coils", "1"),
                        ("discrete_inputs", "2"),
                    ]
                    found_section = False
                    if isinstance(data, dict):
                        for section_key, fc_code in section_map:
                            regs = data.get(section_key)
                            if isinstance(regs, list) and regs:
                                found_section = True
                                for item in regs:
                                    if isinstance(item, dict):
                                        row = dict(item)
                                        if "RegisterType" not in row and "function_code" not in row:
                                            row["RegisterType"] = fc_code
                                        if "scale_factor" in row and "Factor" not in row:
                                            row["Factor"] = row["scale_factor"]
                                        if "data_type" in row and "Type" not in row:
                                            row["Type"] = row["data_type"]
                                        if "units" in row and "Unit" not in row:
                                            row["Unit"] = row["units"]
                                        if "access" in row and "Action" not in row:
                                            row["Action"] = row["access"]
                                        yield row

                        if not found_section:
                            regs_list = (
                                data.get("registers")
                                if isinstance(data.get("registers"), list)
                                else None
                            )
                            if regs_list:
                                for item in regs_list:
                                    if isinstance(item, dict):
                                        yield dict(item)
                    elif isinstance(data, list):
                        for item in data:
                            if isinstance(item, dict):
                                yield dict(item)
                except OSError as e:
                    logging.error(f"File IO Error extracting from JSON {filepath}: {e}")
                    raise ExtractionError(f"JSON reading failed in {filepath}: {e}") from e
                except json.JSONDecodeError as e:
                    logging.error(f"JSON Parsing Error in {filepath}: {e}")
                    raise ExtractionError(f"JSON parsing failed in {filepath}: {e}") from e

            yield json_generator()

        return json_tables_generator()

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
        if not tables:
            return

        assigned_tags: set[str] = set()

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
                col_map=col_map,
                length_is_register_quantity=length_is_register_quantity,
            ) -> dict[str, Any] | None:
                nonlocal current_section_reg_type, last_valid_name, last_emitted_addr

                # Check if row is a section banner containing Function Code / Register Type
                row_str_values = " ".join(str(v) for v in r.values() if v is not None)
                row_str_low = row_str_values.lower()
                if any(
                    k in row_str_low
                    for k in ("function code", "function", "fonction", "modbus addr", "fc0", "fc1")
                ):
                    if (
                        "0x02" in row_str_low
                        or "discrete inputs" in row_str_low
                        or "read coil status" in row_str_low
                    ):
                        current_section_reg_type = "Discrete Input"
                    elif "0x04" in row_str_low or "input registers" in row_str_low:
                        current_section_reg_type = "Input Register"
                    elif (
                        "0x01" in row_str_low
                        or "0x05" in row_str_low
                        or "0x0f" in row_str_low
                        or "write coil" in row_str_low
                        or "multiple coil" in row_str_low
                        or "single coil" in row_str_low
                        or "read coils" in row_str_low
                    ):
                        current_section_reg_type = "Coil"
                    elif (
                        "0x03" in row_str_low
                        or "0x16" in row_str_low
                        or "0x06" in row_str_low
                        or "0x10" in row_str_low
                        or "holding" in row_str_low
                    ):
                        current_section_reg_type = "Holding Register"

                new_row = {target: r.get(src_col) for target, src_col in col_map.items()}
                if col_map.get("Address") == "__high_low_combined__":
                    raw_hi = str(r.get(col_map["HighByte"], "") or "").strip()
                    raw_lo = str(r.get(col_map["LowByte"], "") or "").strip()
                    if raw_hi and raw_lo:
                        addr_val = f"0x{raw_hi.zfill(2)}{raw_lo.zfill(2)}"
                    else:
                        return None
                else:
                    raw_address = new_row.get("Address")
                    addr_val = str(raw_address).strip() if raw_address is not None else ""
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
                    if re.match(r"^\d{1,3},\d{3}$", compact_addr):
                        clean_num = compact_addr.replace(",", "")
                    else:
                        first_addr_tok = compact_addr.split(",")[0].strip()
                        clean_num = RE_CLEAN_WHITESPACE.sub("", first_addr_tok)
                        compact_addr = clean_num
                else:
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

                if dtype == "BITS" and "_" not in addr:
                    if sbit != "":
                        if slen == "":
                            slen = "1"
                    else:
                        sbit = "0"
                        if slen == "":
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

                # Gain column expresses a divisor (e.g. Huawei 10 -> 0.1 multiplier)
                factor = new_row.get("Factor")
                if factor is None or str(factor).strip() == "":
                    gain_str = str(new_row.get("Gain", "")).strip()
                    compact_gain = RE_CLEAN_WHITESPACE.sub("", gain_str)
                    if compact_gain.isdigit():
                        gain_str = compact_gain
                    if gain_str:
                        gain_val = Generator._parse_numeric(gain_str, default=0.0)
                        if gain_val:
                            new_row["Factor"] = str(1.0 / gain_val)
                    elif (
                        new_row.get("ScaleFactor") is not None
                        and str(new_row.get("ScaleFactor", "")).strip() != ""
                    ):
                        try:
                            sf_raw = str(new_row["ScaleFactor"]).strip()
                            sf_num = float(sf_raw)
                            if -6 <= sf_num <= 6 and sf_num.is_integer() and "." not in sf_raw:
                                new_row["Factor"] = str(10.0 ** int(sf_num))
                            elif sf_num != 0:
                                new_row["Factor"] = str(1.0 / sf_num)
                                new_row["ScaleFactor"] = "0"
                        except (ValueError, OverflowError):
                            pass

                if new_row.get("Factor") is not None:
                    new_row["Factor"] = str(Generator._parse_numeric(new_row["Factor"], 1.0))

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
                if not new_row.get("Action"):
                    rw_str = str(new_row.get("ReadWrite") or "").strip()
                    n_low = var_name.lower()
                    if "reserve" in n_low or "reserved" in n_low or n_low in ("res", "res.", "nc"):
                        new_row["Action"] = "0"
                    elif rw_str:
                        new_row["Action"] = rw_str
                    elif var_name:
                        fc_val = str(new_row.get("RegisterType") or "4").strip()
                        new_row["Action"] = infer_action_code(var_name, fc=fc_val, rw_field=rw_str)

                if not new_row.get("RegisterType"):
                    new_row["RegisterType"] = (
                        r.get("RegisterType") or current_section_reg_type or "Holding Register"
                    )
                elif current_section_reg_type and new_row.get("RegisterType") in (
                    "Holding Register",
                    "",
                ):
                    new_row["RegisterType"] = current_section_reg_type

                last_emitted_addr = addr_val
                return new_row

            for row in itertools.chain(buffer, iterator):
                processed = process_row(row)
                if processed:
                    yield processed


def main() -> None:
    """Command-line entrypoint for the standalone extractor script."""
    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
    parser = argparse.ArgumentParser(description="Extract register information from documentation.")
    parser.add_argument("input_file", help="Path to input document (PDF, Excel, CSV, XML)")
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

    mapping = {}
    if args.mapping:
        with open(args.mapping, encoding="utf-8") as f:
            mapping = json.load(f)
    extractor = Extractor(mapping)
    ext = os.path.splitext(args.input_file)[1].lower()
    pages = args.pages

    if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        raw = extractor.extract_from_excel(args.input_file, args.sheet)
    elif ext == ".pdf":
        raw = extractor.extract_from_pdf(args.input_file, pages)
    elif ext == ".csv":
        raw = extractor.extract_from_csv(args.input_file)
    elif ext == ".xml":
        raw = extractor.extract_from_xml(args.input_file)
    else:
        logging.error(f"Unsupported extension: {ext}")
        sys.exit(1)

    mapped = list(extractor.map_and_clean(raw, args.address_offset))

    output_context = staged_text_output(args.output) if args.output else nullcontext(sys.stdout)
    with output_context as out:
        writer = csv.DictWriter(
            out,
            fieldnames=[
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
            ],
            extrasaction="ignore",
        )
        writer.writeheader()
        writer.writerows(mapped)


if __name__ == "__main__":
    main()
