#!/usr/bin/env python3
"""Header matching, column inference, and scaling normalization for Modbus tables."""

from __future__ import annotations

import difflib
import math
import re
from collections.abc import Callable, Iterable, Sequence
from functools import lru_cache
from typing import Any

from DefFileGenerator.core.protocol_intel import parse_scaling_expression
from DefFileGenerator.def_gen import Generator
from DefFileGenerator.knowledge_miner import parse_function_code_from_text

from .security import ExtractionError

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


_REGISTER_TYPES = {
    "1": "Coil",
    "2": "Discrete Input",
    "3": "Holding Register",
    "4": "Input Register",
}
_SECTION_CODE = re.compile(
    r"\b(?:function\s+code|code\s+fonction|\bfc\b|\bfc(?=\d))\s*(?:[:=]\s*)?"
    r"(0x(?:0[1-6f]|10)|0?[1-6]|1[056])\b",
    re.IGNORECASE,
)
_SECTION_LABEL = re.compile(
    r"\b(?:read coils?|write coils?|multiple coils?|single coils?|discrete inputs?|"
    r"input reg(?:ister)?s?|holding reg(?:ister)?s?|"
    r"registres?\s+d['\u2019]entr[e\u00e9]e|registres?\s+de\s+maintien|"
    r"eingangsregister|halteregister)\b",
    re.IGNORECASE,
)
_HEADING_SECTION_LABEL = re.compile(
    r"\b(?:coils?|discrete(?:\s+inputs?)?|inputs?|holding)\b",
    re.IGNORECASE,
)
_CODE_ALIASES = Generator().register_type_map


def _section_register_type(text: str) -> str | None:
    """Only explicit section labels may establish a default function code."""
    code = _SECTION_CODE.search(text)
    if code:
        token = code[1].casefold()
        mapped = _CODE_ALIASES.get("15" if token == "0x0f" else token)
        if mapped in _REGISTER_TYPES:
            return _REGISTER_TYPES[mapped]
    if _SECTION_LABEL.search(text):
        return _REGISTER_TYPES[parse_function_code_from_text(text)]
    return None


def section_register_type_from_heading(text: str) -> str | None:
    """Resolve Modbus function code from an explicit section heading or caption."""
    explicit = _section_register_type(text)
    if explicit:
        return explicit
    m = _HEADING_SECTION_LABEL.search(text)
    if not m:
        return None
    tok = m.group(0).casefold()
    if tok.startswith("coil"):
        return _REGISTER_TYPES["1"]
    if tok.startswith("discrete"):
        return _REGISTER_TYPES["2"]
    if tok.startswith("holding"):
        return _REGISTER_TYPES["3"]
    if tok.startswith("input"):
        return _REGISTER_TYPES["4"]
    return None


COLUMN_MAPPING: dict[str, list[str]] = {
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
        "funktionscode",
        "codigo funcion",
        "código función",
        "codice funzione",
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
        "dirección",
        "direccion",
        "indirizzo",
        "reg. addr",
        "reg addr",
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
        "nombre",
        "descripción",
        "descripcion",
        "descrizione",
        "nome",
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
        "datentyp",
        "tipo de datos",
        "tipo dato",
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
        "unidad",
        "unità",
        "unita",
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
        "skalierung",
        "escala",
        "fattore",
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
        "desplazamiento",
        "偏置",
    ],
    "ScaleFactor": ["scalefactor", "scale factor", "sf"],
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
        "anzahl register",
        "registeranzahl",
        "longitud",
        "lunghezza",
        "长度",
    ],
    "StartBit": ["startbit", "start bit", "bit offset", "start_bit"],
}


def normalize_type(t: Any) -> str:
    """Normalize a data type description using the Generator's normalization logic."""
    return Generator.normalize_type(t)


def fuzzy_header_score(source: str, patterns: Iterable[str]) -> float:
    """Recognize PDF headers whose glyph order was fragmented or reversed."""
    source_compact = RE_HEADER_ALNUM.sub("", source.lower())
    if not 4 <= len(source_compact) <= 256:
        return 0.0
    return _cached_header_score(source_compact, tuple(patterns))


def fuzzy_header_matches(source: str, patterns: Iterable[str]) -> bool:
    return fuzzy_header_score(source, patterns) >= 0.75


def infer_table_columns(table: list[list[Any]]) -> list[str] | None:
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
                        if v_clean.lower() == "ah":
                            raise ValueError("Ambiguous unit Ah")
                        val_int = int(v_clean[:-1], 16)
                    elif v_clean.isascii() and v_clean.isdigit():
                        val_int = int(v_clean, 10)
                    else:
                        val_int = int(v_clean, 0)
                    if 0 <= val_int <= 65535:
                        col_scores[c]["addr"] += 1
                        # Preserve the preference for register-map addresses
                        # over small row indices/counts when both are present.
                        if (
                            v_clean.lower().startswith("0x")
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


def is_secondary_header_row(row: Iterable[Any]) -> bool:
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


def normalize_scaling(
    row: dict[str, Any],
    line: int,
    report_fn: Callable[[int, str, str, str], None] | None = None,
) -> None:
    """Validate raw scaling inputs before resolving multiplier and divisor precedence."""

    def _report(lno: int, code: str, field: str, message: str) -> None:
        if report_fn is not None:
            report_fn(lno, code, field, message)

    if str(row.get("Gain", "")).strip().casefold() == "n/a":
        _report(line, "NOT_APPLICABLE", "Gain", "No gain specified for this register")
        row["Gain"] = ""
    values: dict[str, float] = {}
    for field in ("Gain", "Offset", "ScaleFactor", "Factor"):
        raw = row.get(field)
        if raw is None or not str(raw).strip():
            continue
        if not isinstance(raw, bool) and field in ("Gain", "ScaleFactor", "Factor"):
            raw_str = str(raw).strip()
            has_expr_syntax = any(
                op in raw_str for op in ("x", "X", "*", "\u00d7", "/", "\u00f7", "^", ":")
            ) or bool(re.search(r"[A-Za-z%\u00b0\u2103\u2109\u03a9]", raw_str))
            if has_expr_syntax:
                parsed_expr = parse_scaling_expression(raw_str)
                if parsed_expr is not None:
                    expr_gain, expr_offset = parsed_expr
                    values["Factor"] = expr_gain
                    if field == "ScaleFactor" or "ScaleFactor" in row:
                        row["ScaleFactor"] = "0"
                    if expr_offset != 0.0:
                        existing_off = str(row.get("Offset") or "").strip()
                        if not existing_off:
                            row["Offset"] = str(expr_offset)
                            values["Offset"] = expr_offset
                        else:
                            base_off = Generator._parse_numeric(existing_off, default=math.nan)
                            if math.isfinite(base_off):
                                combined_off = base_off + expr_offset
                                row["Offset"] = str(combined_off)
                                values["Offset"] = combined_off
                    _report(
                        line,
                        "SCALING_EXPR_PARSED",
                        field,
                        f"Parsed scaling expression {raw!r} -> factor={expr_gain}, offset={expr_offset}",
                    )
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
            _report(line, "INVALID_SCALING", field, str(exc))
            raise ExtractionError(f"Invalid {field} at row {line}") from exc
        values[field] = parsed

    if "Factor" in values:
        row["Factor"] = str(values["Factor"])
    elif "Gain" in values:
        row["Factor"] = str(1.0 / values["Gain"])
    elif "ScaleFactor" in values:
        scale = values["ScaleFactor"]
        token = str(row["ScaleFactor"]).strip()
        if -6 <= scale <= 6 and float(scale).is_integer() and not any(c in token for c in ".,/"):
            row["Factor"] = str(10.0 ** int(scale))
        elif scale and math.isfinite(1.0 / scale):
            row["Factor"] = str(1.0 / scale)
        elif scale == 0:
            row["Factor"] = "1.0"
        else:
            _report(line, "INVALID_SCALING", "ScaleFactor", "Invalid scale divisor")
            raise ExtractionError(f"Invalid ScaleFactor at row {line}")
        row["ScaleFactor"] = "0"


# -----------------------------------------------------------------------------
# Footnote Recovery, Bitfield/Enum Sub-Tables, and SunSpec SF Helpers
# -----------------------------------------------------------------------------

_SUPERSCRIPT_MAP: dict[str, str] = {
    "\u00b9": "1",
    "\u00b2": "2",
    "\u00b3": "3",
    "\u2074": "4",
    "\u2075": "5",
    "\u2076": "6",
    "\u2077": "7",
    "\u2078": "8",
    "\u2079": "9",
}
_FOOTNOTE_DEF_RE = re.compile(
    r"^\s*(?:(?:note|footnote|remarque|hinweis)\s*)?"
    r"(?:\*(\d{1,2})|(\d{1,2})\)|\[\^?(\*?\d{1,2})\]|(\*{1,3}))"
    r"(?:\s*[:.\-\u2013]\s*|\s+)(.+?)\s*$",
    re.IGNORECASE,
)
_FOOTNOTE_NUM_DOT_RE = re.compile(
    r"^\s*(\d{1,2})\.\s+((?:scale|factor|gain|offset|multiply|divide|unit|note|supported|only|see|valid|when|if|for)\b.+?)\s*$",
    re.IGNORECASE,
)
_FOOTNOTE_INLINE_MARKER_RE = re.compile(
    r"(?:\s*(?:\*(\d{1,2})|(\d{1,2})\)|\[\^?(\*?\d{1,2})\]|([\u00b9\u00b2\u00b3\u2074-\u2079])))\s*$"
)
_FOOTNOTE_PAREN_MARKER_RE = re.compile(r"\s*\((\*?\d{1,2})\)\s*$")
_FOOTNOTE_SCALE_KV_RE = re.compile(
    r"\b(?:scale(?:\s*factor)?|scaling|factor|resolution|multiplier)\s*[:=]\s*([+-]?(?:\d+(?:\.\d+)?|\.\d+)|[x*\u00d7/]\s*\d+(?:\.\d+)?|10\s*(?:\^|\*\*)\s*[+-]?\d+)",
    re.IGNORECASE,
)
_FOOTNOTE_GAIN_KV_RE = re.compile(
    r"\bgain\s*[:=]\s*([+-]?(?:\d+(?:\.\d+)?|\.\d+))",
    re.IGNORECASE,
)
_FOOTNOTE_MUL_RE = re.compile(
    r"\b(?:multiply|multiplied)\s+by\s+([+-]?(?:\d+(?:\.\d+)?|\.\d+))",
    re.IGNORECASE,
)
_FOOTNOTE_DIV_RE = re.compile(
    r"\b(?:divide|divided)\s+by\s+([+-]?(?:\d+(?:\.\d+)?|\.\d+))",
    re.IGNORECASE,
)
_FOOTNOTE_OFFSET_KV_RE = re.compile(
    r"\boffset\s*[:=]\s*([+-]?(?:\d+(?:\.\d+)?|\.\d+))",
    re.IGNORECASE,
)
_SUNSSF_SYMBOL_RE = re.compile(r"^[A-Za-z][A-Za-z0-9_]*_SF$")


def is_sunssf_symbol(token: Any) -> bool:
    """Return True when *token* looks like a SunSpec scale-factor symbol (e.g. 'A_SF')."""
    if not isinstance(token, str):
        return False
    return _SUNSSF_SYMBOL_RE.fullmatch(token.strip()) is not None


def extract_footnote_definitions(lines: Iterable[str]) -> dict[str, str]:
    """Extract footnote key->text mappings from trailing or adjacent document lines."""
    defs: dict[str, str] = {}
    for raw in lines:
        line = str(raw).strip()
        if not line or len(line) > 500:
            continue
        m = _FOOTNOTE_DEF_RE.match(line)
        if m:
            raw_key = m.group(1) or m.group(2) or m.group(3) or m.group(4) or ""
            key = raw_key.lstrip("*").strip() if raw_key != "*" else "*"
            note = m.group(5).strip()
            if key and note:
                defs[key] = note
                if raw_key.startswith("*") and raw_key != "*":
                    defs[raw_key] = note
            continue
        m2 = _FOOTNOTE_NUM_DOT_RE.match(line)
        if m2:
            key = m2.group(1).strip()
            note = m2.group(2).strip()
            if key and note and key not in defs:
                defs[key] = note
    return defs


def parse_footnote_scaling(note_text: str) -> tuple[float | None, float | None]:
    """Resolve unambiguous (factor, offset) hints from a footnote text string."""
    if not note_text or not isinstance(note_text, str):
        return None, None
    factor: float | None = None
    offset: float | None = None

    direct = parse_scaling_expression(note_text.strip())
    if direct is not None:
        return direct[0], (direct[1] if direct[1] != 0.0 else None)

    if m := _FOOTNOTE_SCALE_KV_RE.search(note_text):
        token = m.group(1).strip()
        parsed = parse_scaling_expression(token)
        if parsed is not None:
            factor = parsed[0]
            if parsed[1] != 0.0:
                offset = parsed[1]
        else:
            val = Generator._parse_numeric(token, default=math.nan)
            if math.isfinite(val) and val != 0:
                factor = val
    elif m := _FOOTNOTE_GAIN_KV_RE.search(note_text):
        gain = Generator._parse_numeric(m.group(1), default=math.nan)
        if math.isfinite(gain) and gain != 0 and math.isfinite(1.0 / gain):
            factor = 1.0 / gain
    elif m := _FOOTNOTE_MUL_RE.search(note_text):
        val = Generator._parse_numeric(m.group(1), default=math.nan)
        if math.isfinite(val) and val != 0:
            factor = val
    elif m := _FOOTNOTE_DIV_RE.search(note_text):
        div = Generator._parse_numeric(m.group(1), default=math.nan)
        if math.isfinite(div) and div != 0 and math.isfinite(1.0 / div):
            factor = 1.0 / div

    if m_off := _FOOTNOTE_OFFSET_KV_RE.search(note_text):
        off = Generator._parse_numeric(m_off.group(1), default=math.nan)
        if math.isfinite(off):
            offset = off

    return factor, offset


def extract_cell_footnote_markers(
    text: str, known_keys: Iterable[str] = ()
) -> tuple[str, list[str]]:
    """Strip explicit trailing footnote markers from a cell string and return (clean, markers)."""
    if not text:
        return "", []
    known = {str(k).strip() for k in known_keys if str(k).strip()}
    markers: list[str] = []
    cleaned = text.strip()
    for _ in range(3):
        m = _FOOTNOTE_INLINE_MARKER_RE.search(cleaned)
        if m:
            raw_tok = m.group(1) or m.group(2) or m.group(3) or m.group(4) or ""
            key = _SUPERSCRIPT_MAP.get(raw_tok, raw_tok).lstrip("*").strip()
            if m.group(1) or m.group(2) or m.group(4) or key in known or raw_tok in known:
                markers.append(key if key else raw_tok)
                cleaned = cleaned[: m.start()].rstrip()
                continue
        m_paren = _FOOTNOTE_PAREN_MARKER_RE.search(cleaned)
        if m_paren:
            raw_tok = m_paren.group(1)
            key = raw_tok.lstrip("*").strip()
            if key in known or raw_tok in known:
                markers.append(key)
                cleaned = cleaned[: m_paren.start()].rstrip()
                continue
        break
    markers.reverse()
    return cleaned, markers


def apply_footnotes_to_row(row: dict[str, Any], footnotes: dict[str, str]) -> None:
    """Attach matching footnote notes to *row* and resolve clear scale/offset notes."""
    if not footnotes:
        return
    known_keys = set(footnotes.keys())
    found_notes: list[dict[str, str]] = list(row.get("footnotes") or [])
    seen_markers = {str(item.get("marker", "")) for item in found_notes}
    scaling_marker_found = False

    for key, val in list(row.items()):
        if key in {"footnotes", "bit_allocations", "enum_values"} or not isinstance(val, str):
            continue
        cleaned, markers = extract_cell_footnote_markers(val, known_keys)
        if not markers:
            continue
        matched = [m for m in markers if m in footnotes or f"*{m}" in footnotes]
        if not matched:
            continue
        row[key] = cleaned
        key_low = key.casefold()
        if any(tok in key_low for tok in ("factor", "gain", "scale", "offset", "res")):
            scaling_marker_found = True
        for marker in matched:
            note_txt = footnotes.get(marker) or footnotes.get(f"*{marker}", "")
            if marker not in seen_markers and note_txt:
                found_notes.append({"marker": marker, "text": note_txt})
                seen_markers.add(marker)

    if not found_notes:
        return
    row["footnotes"] = found_notes

    for note in found_notes:
        fn_factor, fn_offset = parse_footnote_scaling(note["text"])
        if fn_factor is not None:
            has_explicit_factor = any(
                str(row.get(k) or "").strip() not in {"", "1", "1.0"}
                for k in ("Factor", "Gain", "ScaleFactor")
            )
            if not has_explicit_factor or scaling_marker_found:
                row["Factor"] = str(fn_factor)
        if fn_offset is not None:
            has_explicit_offset = str(row.get("Offset") or "").strip() not in {"", "0", "0.0"}
            if not has_explicit_offset or scaling_marker_found:
                row["Offset"] = str(fn_offset)


_BIT_SINGLE_RE = re.compile(r"^(?:bits?|b)?\s*(\d{1,2})$", re.IGNORECASE)
_BIT_RANGE_RE = re.compile(
    r"^(?:bits?\s*)?b?(\d{1,2})\s*(?:\.\.|[-\u2013\u2014:])\s*b?(\d{1,2})$",
    re.IGNORECASE,
)
_BIT_SHIFT_RE = re.compile(r"^1\s*<<\s*(\d{1,2})$")
_BIT_MASK_HEX_RE = re.compile(r"^(?:0x([0-9a-fA-F]{1,8})|([0-9a-fA-F]{1,8})h)$", re.IGNORECASE)
_BIT_PREFIX_LINE_RE = re.compile(
    r"^\s*(?:bits?\s*\d{1,2}(?:\s*(?:\.\.|[-\u2013\u2014:])\s*\d{1,2})?|0x[0-9a-fA-F]{1,8}|[0-9a-fA-F]{1,8}h|1\s*<<\s*\d{1,2})\s*[:=\-\u2013]?\s*(.*)$",
    re.IGNORECASE,
)


def parse_bit_spec(token: str, *, max_bits: int = 32) -> tuple[int, int, str] | None:
    """Parse 'Bit 0', 'Bit 0..3', '0x0001', or '1<<4' into (start_bit, bit_length, hex_mask)."""
    if not token or not isinstance(token, str):
        return None
    s = token.strip()
    if m := _BIT_RANGE_RE.fullmatch(s):
        a, b = int(m.group(1)), int(m.group(2))
        lo, hi = min(a, b), max(a, b)
        length = hi - lo + 1
        if 0 <= lo < max_bits and 1 <= length <= max_bits - lo:
            mask = ((1 << length) - 1) << lo
            return lo, length, f"0x{mask:04X}"
        return None
    if m := _BIT_SINGLE_RE.fullmatch(s):
        bit = int(m.group(1))
        if 0 <= bit < max_bits:
            return bit, 1, f"0x{1 << bit:04X}"
        return None
    if m := _BIT_SHIFT_RE.fullmatch(s):
        bit = int(m.group(1))
        if 0 <= bit < max_bits:
            return bit, 1, f"0x{1 << bit:04X}"
        return None
    if m := _BIT_MASK_HEX_RE.fullmatch(s):
        hex_digits = m.group(1) or m.group(2)
        mask = int(hex_digits, 16)
        if mask <= 0:
            return None
        lsb = (mask & -mask).bit_length() - 1
        shifted = mask >> lsb
        # Contiguous bit range check: shifted + 1 must be a power of two.
        if (shifted & (shifted + 1)) == 0:
            length = shifted.bit_length()
            if lsb + length <= max_bits:
                return lsb, length, f"0x{mask:04X}"
        return None
    return None


def is_bitfield_subtable_headers(headers: Sequence[str]) -> bool:
    """Detect standalone bitfield definition table headers like ['Bit', 'Description']."""
    norm = [
        RE_CLEAN_WHITESPACE.sub(" ", str(h).strip().casefold()) for h in headers if str(h).strip()
    ]
    if len(norm) < 2 or len(norm) > 5:
        return False
    has_addr = any(
        h in {"address", "addr", "adresse", "register", "reg", "registre", "offset"} for h in norm
    )
    if has_addr:
        return False
    has_bit = any(
        h in {"bit", "bits", "bit position", "bit pos", "bit no", "mask", "bit mask", "bitmask"}
        or h.startswith("bit ")
        for h in norm
    )
    has_desc = any(
        any(
            term in h
            for term in (
                "name",
                "description",
                "meaning",
                "signal",
                "fault",
                "alarm",
                "status",
                "comment",
            )
        )
        for h in norm
    )
    return has_bit and has_desc


def is_enum_subtable_headers(headers: Sequence[str]) -> bool:
    """Detect standalone enum value table headers like ['Value', 'Meaning']."""
    norm = [
        RE_CLEAN_WHITESPACE.sub(" ", str(h).strip().casefold()) for h in headers if str(h).strip()
    ]
    if len(norm) < 2 or len(norm) > 4:
        return False
    has_addr = any(
        h in {"address", "addr", "adresse", "register", "reg", "registre", "offset", "bit", "bits"}
        for h in norm
    )
    if has_addr:
        return False
    has_val = any(h in {"value", "val", "code", "enum", "state", "id"} for h in norm)
    has_desc = any(
        any(term in h for term in ("name", "description", "meaning", "status", "state", "label"))
        for h in norm
    )
    return has_val and has_desc
