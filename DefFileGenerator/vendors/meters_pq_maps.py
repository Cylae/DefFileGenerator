"""Certified Energy, Thermal & Power Quality Meter definitions (Wave 4).

Covers primary manufacturer documentation archived in ``sources/``:
- ORNO OR-WE-514 / OR-WE-515 (``ORNO_OR-WE-514_515_Modbus.pdf``)
- Kamstrup MULTICAL 403 / 603 / 803 (``Kamstrup_MULTICAL_Modbus_Datagrams.pdf``)
- DENT Instruments PowerScout 3037 (``DENT_PS3037_Manual.pdf``)
- Hager ECR140D / ECR380D / ECR180T (``Hager_Modbus_Table_Summary.pdf`` rev 1.14)
- Phoenix Contact EEM-EM375 (``Phoenix-Contact-EEM-EM375-Energy-Meters-With-MID-Approval-User-Manual.pdf``)
- Carlo Gavazzi WM50 (``wm50_modbus_registers.pdf``)
- Shelly Pro Switch Gen2 (``Shelly_Gen2_Switch_Official_Docs.html``)
- Socomec DIRIS A20, A30, A-40, Digiware I-30AC MID & U-31DC (official HTML tables)
"""

from __future__ import annotations

import hashlib
import json
import re
from html.parser import HTMLParser
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any, NamedTuple

import pdfplumber

from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
from DefFileGenerator.io_utils import staged_bytes_output, staged_text_output
from DefFileGenerator.versioning import update_range_versions
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini


class MeterPoint(NamedTuple):
    address: int
    fc: int
    name: str
    dtype: str
    size: int = 1
    gain: float = 1.0
    unit: str = ""
    tag: str = ""


class MeterProfileSpec(NamedTuple):
    vendor: str
    range_name: str
    eq_type: str
    source_rel: str
    source_sha256: str
    source_bytes: int
    description: str


def _sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


METER_SPECS: tuple[MeterProfileSpec, ...] = (
    MeterProfileSpec(
        "ORNO",
        "OR_WE_514_515",
        "MET",
        "sources/ORNO/ORNO_OR-WE-514_515_Modbus.pdf",
        "6a9d42d0ea28a40d0fe5811f544c222a054d6d907cf3c66c9075d66b9c3dab66",
        64_683,
        "ORNO OR-WE-514 / OR-WE-515 MID Energy Meter (Modbus RTU)",
    ),
    MeterProfileSpec(
        "Kamstrup",
        "MULTICAL_403_603_803",
        "MET",
        "sources/Kamstrup/Kamstrup_MULTICAL_Modbus_Datagrams.pdf",
        "",
        0,
        "Kamstrup MULTICAL 403 / 603 / 803 Thermal Energy Meter (Datagram xx-yy-300)",
    ),
    MeterProfileSpec(
        "Kamstrup",
        "MULTICAL_803_Extended",
        "MET",
        "sources/Kamstrup/Kamstrup_MULTICAL_Modbus_Datagrams.pdf",
        "",
        0,
        "Kamstrup MULTICAL 803 Extended Thermal Meter (Datagram xx-yy-302)",
    ),
    MeterProfileSpec(
        "DENT",
        "PowerScout_3037",
        "MET",
        "sources/DENT/DENT_PS3037_Manual.pdf",
        "",
        0,
        "DENT Instruments PowerScout 3037 Submeter (Absolute 40001+ Offset Map)",
    ),
    MeterProfileSpec(
        "Hager",
        "ECR380D_3P",
        "MET",
        "sources/Hager/Hager_Modbus_Table_Summary.pdf",
        "",
        0,
        "Hager ECR380D / ECA380D Three-Phase 80A Energy Meter (rev 1.14)",
    ),
    MeterProfileSpec(
        "Hager",
        "ECR140D_1P",
        "MET",
        "sources/Hager/Hager_Modbus_Table_Summary.pdf",
        "",
        0,
        "Hager ECR140D Single-Phase 40A Energy Meter (rev 1.14)",
    ),
    MeterProfileSpec(
        "Hager",
        "ECR180T_3x1P",
        "MET",
        "sources/Hager/Hager_Modbus_Table_Summary.pdf",
        "",
        0,
        "Hager ECR180T Triple Single-Phase 80A Energy Meter (rev 1.14)",
    ),
    MeterProfileSpec(
        "PhoenixContact",
        "EEM_EM375",
        "MET",
        "sources/PhoenixContact/Phoenix-Contact-EEM-EM375-Energy-Meters-With-MID-Approval-User-Manual.pdf",
        "",
        0,
        "Phoenix Contact EEM-EM375 MID Three-Phase Energy Meter",
    ),
    MeterProfileSpec(
        "CarloGavazzi",
        "WM50",
        "MET",
        "sources/CarloGavazzi/wm50_modbus_registers.pdf",
        "",
        0,
        "Carlo Gavazzi WM50 Power Quality Analyzer (FC 04 IEEE 754)",
    ),
    MeterProfileSpec(
        "Shelly",
        "Pro_Switch",
        "OTH",
        "sources/Shelly/Shelly_Gen2_Switch_Official_Docs.html",
        "",
        0,
        "Shelly Gen2/Pro Switch Component (Modbus FC 04 Channel 0)",
    ),
    MeterProfileSpec(
        "Socomec",
        "DIRIS_A20",
        "MET",
        "sources/Socomec/DIRIS-A20-HTML_COMMUNICATION-TABLE_2018-01_CMT_EN.html",
        "",
        0,
        "Socomec DIRIS A-20 Multifunction Meter (Official HTML Table)",
    ),
    MeterProfileSpec(
        "Socomec",
        "DIRIS_A30",
        "MET",
        "sources/Socomec/DIRIS-A30_COMMUNICATION-TABLE_2018-01_CMT_EN.html",
        "",
        0,
        "Socomec DIRIS A-30 Multifunction Meter (Official HTML Table)",
    ),
    MeterProfileSpec(
        "Socomec",
        "DIRIS_A40",
        "MET",
        "sources/Socomec/DIRIS-A-40_COMMUNICATION-TABLE_2019-03_CMT_EN.html",
        "",
        0,
        "Socomec DIRIS A-40 Multifunction Meter (Official HTML Table)",
    ),
    MeterProfileSpec(
        "Socomec",
        "DIRIS_Digiware_I30AC_MID",
        "MET",
        "sources/Socomec/DIRIS-DIGIWARE-I-30AC-MID---CURRENT-MEASUREMENT-MODULE_COMMUNICATION-TABLE_2025-02_CMT-HTML-CLIENT_EN (1).html",
        "",
        0,
        "Socomec DIRIS Digiware I-30AC MID Current Measurement Module",
    ),
    MeterProfileSpec(
        "Socomec",
        "DIRIS_Digiware_U31DC",
        "MET",
        "sources/Socomec/DIRIS-DIGIWARE-U-31DC---VOLTAGE-MEASUREMENT-MODULE_COMMUNICATION-TABLE_2025-01_CMT_EN_0 (2).html",
        "",
        0,
        "Socomec DIRIS Digiware U-31DC Voltage Measurement Module",
    ),
)


def _clean_cell(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def _clean_name(raw: str, max_len: int = 64) -> str:
    txt = re.sub(r"\s+", " ", raw).strip().replace(";", ",")
    if len(txt) > max_len:
        txt = txt[:max_len].rstrip(" ,-_")
    return txt


def _norm_unit(raw: str) -> str:
    txt = raw.strip()
    if txt in {"", "-", "--", "—", "/", "1"}:
        return ""
    txt = (
        txt.replace("°C", "degC")
        .replace("°F", "degF")
        .replace("m³", "m3")
        .replace("kwh", "kWh")
        .replace("kvarh", "kvarh")
        .replace("kvah", "kVAh")
    )
    return Generator.sanitize_unit(txt)


def _dedupe_and_sort(points: list[MeterPoint]) -> tuple[MeterPoint, ...]:
    by_fc_addr: dict[tuple[int, int], MeterPoint] = {}
    used_names: set[str] = set()
    used_tags: set[str] = set()
    for pt in sorted(points, key=lambda p: (p.fc, p.address, p.name)):
        if pt.address < 0 or pt.address > 65535:
            continue
        if (pt.fc, pt.address) in by_fc_addr:
            continue
        overlap = any(
            existing.fc == pt.fc
            and existing.address < pt.address < existing.address + existing.size
            for existing in by_fc_addr.values()
        ) or any((pt.fc, pt.address + off) in by_fc_addr for off in range(1, pt.size))
        if overlap:
            continue
        name = pt.name
        if name in used_names:
            name = f"{name[:55]}_{pt.address}"
        used_names.add(name)
        tag = pt.tag
        if tag:
            if tag in used_tags:
                tag = ""
            else:
                used_tags.add(tag)
        by_fc_addr[(pt.fc, pt.address)] = pt._replace(name=name, tag=tag)
    return tuple(by_fc_addr.values())


class _HtmlTableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.tables: list[list[list[str]]] = []
        self._cur_tbl: list[list[str]] | None = None
        self._cur_row: list[str] | None = None
        self._cur_cell: list[str] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag == "table":
            self._cur_tbl = []
        elif tag == "tr" and self._cur_tbl is not None:
            self._cur_row = []
        elif tag in ("td", "th") and self._cur_row is not None:
            self._cur_cell = []

    def handle_endtag(self, tag: str) -> None:
        if tag in ("td", "th") and self._cur_cell is not None and self._cur_row is not None:
            self._cur_row.append(_clean_cell("".join(self._cur_cell)))
            self._cur_cell = None
        elif tag == "tr" and self._cur_row is not None and self._cur_tbl is not None:
            if any(self._cur_row):
                self._cur_tbl.append(self._cur_row)
            self._cur_row = None
        elif tag == "table" and self._cur_tbl is not None:
            if self._cur_tbl:
                self.tables.append(self._cur_tbl)
            self._cur_tbl = None

    def handle_data(self, data: str) -> None:
        if self._cur_cell is not None:
            self._cur_cell.append(data)


# ---------------------------------------------------------------------------
# 1. ORNO OR-WE-514 / 515
# ---------------------------------------------------------------------------
def _parse_orno(pdf_path: Path) -> tuple[MeterPoint, ...]:
    points: list[MeterPoint] = []
    # Matches single or 2-reg hex addresses e.g. 130H or 139H-13AH or A000H
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pg in pdf.pages:
            for tbl in pg.extract_tables():
                for row in tbl:
                    if not row or len(row) < 5:
                        continue
                    addr_cell = _clean_cell(row[0]).upper()
                    m_span = re.fullmatch(
                        r"([0-9A-F]{2,4})H(?:\s*-\s*([0-9A-F]{2,4})H)?", addr_cell
                    )
                    if not m_span:
                        continue
                    addr = int(m_span.group(1), 16)
                    end_addr = int(m_span.group(2), 16) if m_span.group(2) else addr
                    name = _clean_name(_clean_cell(row[1]))
                    if not name or "reserve" in name.lower():
                        continue
                    raw_row = " ".join(_clean_cell(c) for c in row)
                    if (
                        "ULONG" in raw_row.upper()
                        or "LONG" in raw_row.upper()
                        or end_addr == addr + 1
                    ):
                        dtype, size = "U32", 2
                    else:
                        dtype, size = "U16", 1
                    gain, unit = 1.0, ""
                    m_u = re.search(
                        r"(\d+(?:\.\d+)?)\s*(Hz|V|A|kw|kvar|kva|kwh|kvarh)\b", raw_row, re.I
                    )
                    if m_u:
                        gain = float(m_u.group(1))
                        unit = _norm_unit(m_u.group(2))
                    points.append(MeterPoint(addr, 3, name, dtype, size=size, gain=gain, unit=unit))
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 2. Kamstrup MULTICAL 403 / 603 / 803 (xx-yy-300 & xx-yy-302)
# ---------------------------------------------------------------------------
_KAMSTRUP_TYPES: dict[str, tuple[str, int]] = {
    "32 bit ieee float": ("F32", 2),
    "32 bit signed integer": ("I32", 2),
    "32 bit unsigned integer": ("U32", 2),
    "16 bit unsigned integer": ("U16", 1),
    "16 bit signed integer": ("I16", 1),
}


def _parse_kamstrup(pdf_path: Path, extended_803: bool) -> tuple[MeterPoint, ...]:
    points: list[MeterPoint] = []
    # Default datagram xx-yy-300: pp. 4-8; MULTICAL 803 xx-yy-302: pp. 13-18
    page_range = range(12, 18) if extended_803 else range(3, 8)
    line_re = re.compile(
        r"^(\d{1,4})\s+([0-9A-Fa-f]{4})\s+(.+?)\s+([12])\s+(Value|Unit|Factor|Time|Date|Info|Status)\s+(32 bit IEEE Float|32 bit Signed Integer|32 bit Unsigned Integer|16 bit Unsigned Integer|16 bit Signed Integer)$",
        re.I,
    )
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in page_range:
            if pno >= len(pdf.pages):
                break
            for raw_ln in (pdf.pages[pno].extract_text() or "").splitlines():
                ln = _clean_cell(raw_ln)
                m = line_re.match(ln)
                if not m:
                    continue
                addr = int(m.group(2), 16)
                desc = m.group(3).strip()
                contents = m.group(5).strip()
                dt_info = _KAMSTRUP_TYPES.get(m.group(6).lower())
                if not dt_info:
                    continue
                dtype, size = dt_info
                label = desc if contents == "Value" else f"{desc} ({contents})"
                points.append(MeterPoint(addr, 3, _clean_name(label), dtype, size=size))
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 3. DENT PowerScout 3037 (Absolute 40001+ Offset Map, pp. 67-75)
# ---------------------------------------------------------------------------
def _parse_dent_ps3037(pdf_path: Path) -> tuple[MeterPoint, ...]:
    points: list[MeterPoint] = []
    row_re = re.compile(r"^(4\d{4})\s+(\d{4})\s+(.+)$")
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in range(66, 75):
            if pno >= len(pdf.pages):
                break
            for raw_ln in (pdf.pages[pno].extract_text() or "").splitlines():
                ln = _clean_cell(raw_ln)
                m = row_re.match(ln)
                if not m:
                    continue
                offset = int(m.group(2))
                desc = _clean_name(m.group(3))
                if not desc or desc.lower().startswith("description"):
                    continue
                points.append(MeterPoint(offset, 3, desc, "U16", size=1))
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 4. Hager ECR380D / ECR140D / ECR180T (rev 1.14)
# ---------------------------------------------------------------------------
def _parse_hager(pdf_path: Path, profile: str) -> tuple[MeterPoint, ...]:
    points: list[MeterPoint] = []
    # Pages 7-15 (indices 6..14) hold Instantaneous Measures + Energies
    row_re = re.compile(
        r"^(\d{5})\s+([0-9A-F]{4})\s+([124])\s+(.+?)\s+(U16|S16|I16|U32|S32|I32)\b(.*)$"
    )
    dt_map = {
        "U16": ("U16", 1),
        "S16": ("I16", 1),
        "I16": ("I16", 1),
        "U32": ("U32", 2),
        "S32": ("I32", 2),
        "I32": ("I32", 2),
    }
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in range(6, 15):
            if pno >= len(pdf.pages):
                break
            txt = pdf.pages[pno].extract_text() or ""
            # Section 8 (p. 9) is strictly 3ple_1P_80 and 3ple_1P_CT
            if "3ple 1P_80" in txt and profile != "ECR180T_3x1P":
                continue
            if "7. Energies" in txt and profile == "ECR180T_3x1P":
                continue
            for raw_ln in txt.splitlines():
                ln = _clean_cell(raw_ln)
                m = row_re.match(ln)
                if not m:
                    continue
                addr = int(m.group(1))
                mid = m.group(4).strip()
                dt_key = m.group(5)
                if "not used" in mid.lower() or dt_key not in dt_map:
                    continue
                dtype, size = dt_map[dt_key]
                # Extract unit/scale token from end of mid
                gain, unit = 1.0, ""
                tokens = mid.rsplit(" ", 1)
                if len(tokens) == 2:
                    name_part, unit_part = tokens[0].strip(), tokens[1].strip()
                    if "/" in unit_part:
                        u_base, div_str = unit_part.split("/", 1)
                        if div_str.isdigit() and int(div_str) > 0:
                            gain = 1.0 / int(div_str)
                            unit = _norm_unit(u_base)
                            mid = name_part
                    elif unit_part in {
                        "kWh",
                        "kvarh",
                        "kVAh",
                        "W",
                        "var",
                        "VA",
                        "A",
                        "V",
                        "Hz",
                        "-",
                    }:
                        unit = _norm_unit(unit_part)
                        mid = name_part
                # Skip single-phase non-applicable L2/L3/L-L lines for 1P_40
                if profile == "ECR140D_1P" and any(
                    k in mid for k in ("(L2", "(L3", "L1-L2", "L2-L3", "L3-L1")
                ):
                    continue
                points.append(
                    MeterPoint(addr, 3, _clean_name(mid), dtype, size=size, gain=gain, unit=unit)
                )
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 5. Phoenix Contact EEM-EM375 (pp. 68-82)
# ---------------------------------------------------------------------------
def _parse_phoenix_em375(pdf_path: Path) -> tuple[MeterPoint, ...]:
    points: list[MeterPoint] = []
    dt_map = {
        "uint32": ("U32", 2),
        "sint32": ("I32", 2),
        "uint16": ("U16", 1),
        "sint16": ("I16", 1),
        "float": ("F32", 2),
    }
    row_re = re.compile(
        r"^(\d{5})\s+0x[0-9A-Fa-f]{4}\s+([12])\s+(.+?)\s+(\d+)\s+(UInt32|SInt32|UInt16|SInt16|Float)$",
        re.I,
    )
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in range(67, min(83, len(pdf.pages))):
            for raw_ln in (pdf.pages[pno].extract_text() or "").splitlines():
                ln = _clean_cell(raw_ln)
                m = row_re.match(ln)
                if not m:
                    continue
                addr = int(m.group(1))
                mid = m.group(3).strip()
                factor = int(m.group(4))
                dtype, size = dt_map[m.group(5).lower()]
                gain = 1.0 / factor if factor > 0 else 1.0
                unit = ""
                parts = mid.rsplit(" ", 1)
                if len(parts) == 2 and parts[1] in {
                    "h",
                    "V",
                    "A",
                    "W",
                    "var",
                    "VA",
                    "kWh",
                    "kvarh",
                    "kVAh",
                    "Hz",
                    "1",
                    "%",
                }:
                    mid = parts[0].strip()
                    unit = _norm_unit(parts[1])
                points.append(
                    MeterPoint(addr, 3, _clean_name(mid), dtype, size=size, gain=gain, unit=unit)
                )
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 6. Carlo Gavazzi WM50 (pp. 4-24, FC 04, IEEE 754 F32)
# ---------------------------------------------------------------------------
def _parse_cg_wm50(pdf_path: Path) -> tuple[MeterPoint, ...]:
    points: list[MeterPoint] = []
    row_re = re.compile(
        r"^3\d{5}\s+([0-9A-Fa-f]{4})h\s+([12])\s+(.+?)\s+(32 bit IEEE 754|32 bit|16 bit)\b", re.I
    )
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in range(3, min(25, len(pdf.pages))):
            for raw_ln in (pdf.pages[pno].extract_text() or "").splitlines():
                ln = _clean_cell(raw_ln)
                m = row_re.match(ln)
                if not m:
                    continue
                addr = int(m.group(1), 16)
                words = int(m.group(2))
                name = _clean_name(m.group(3))
                if not name or "reserved" in name.lower():
                    continue
                is_f32 = "ieee" in m.group(4).lower() and words == 2
                dtype = "F32" if is_f32 else ("U32" if words == 2 else "U16")
                points.append(MeterPoint(addr, 4, name, dtype, size=words))
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 7. Shelly Switch Official HTML
# ---------------------------------------------------------------------------
def _parse_shelly_switch(html_path: Path) -> tuple[MeterPoint, ...]:
    tp = _HtmlTableParser()
    tp.feed(html_path.read_text(encoding="utf-8", errors="replace"))
    points: list[MeterPoint] = []
    for tbl in tp.tables:
        if not any("33000" in " ".join(r) for r in tbl):
            continue
        for row in tbl[1:]:
            if len(row) < 3 or not row[0].isdigit():
                continue
            addr = int(row[0])
            dt_raw = row[1].lower()
            desc = _clean_name(row[2].replace("*", ""))
            if not desc or "reserved" in desc.lower():
                continue
            if "float" in dt_raw:
                dtype, size = "F32", 2
            else:
                dtype, size = "U16", 1
            unit = ""
            if ", W" in row[2]:
                unit = "W"
            elif ", Hz" in row[2]:
                unit = "Hz"
            elif ", Wh" in row[2]:
                unit = "Wh"
            elif "Voltage" in desc:
                unit = "V"
            elif "Current" in desc:
                unit = "A"
            points.append(MeterPoint(addr, 4, desc, dtype, size=size, unit=unit))
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 8. Socomec DIRIS Official HTML Communication Tables
# ---------------------------------------------------------------------------
_SOCOMEC_DTYPE_MAP: dict[str, tuple[str, int]] = {
    "U8": ("U16", 1),
    "U8_HEX": ("U16", 1),
    "U16": ("U16", 1),
    "U16_HEX": ("U16", 1),
    "S16": ("I16", 1),
    "U32": ("U32", 2),
    "U32_HEX": ("U32", 2),
    "U32_IP": ("U32", 2),
    "S32": ("I32", 2),
    "F32": ("F32", 2),
    "S64": ("I64", 4),
    "U64": ("U64", 4),
    "U64_HEX": ("U64", 4),
}


def _parse_socomec_html(html_path: Path) -> tuple[MeterPoint, ...]:
    tp = _HtmlTableParser()
    tp.feed(html_path.read_text(encoding="utf-8", errors="replace"))
    points: list[MeterPoint] = []
    for tbl in tp.tables:
        if not tbl or not tbl[0] or "Dec address" not in tbl[0][0]:
            continue
        for row in tbl[1:]:
            if len(row) < 6 or not row[0].isdigit():
                continue
            addr = int(row[0])
            dt_key = row[5].strip().upper()
            if dt_key not in _SOCOMEC_DTYPE_MAP:
                continue
            dtype, size = _SOCOMEC_DTYPE_MAP[dt_key]
            words_raw = row[2].strip()
            if words_raw.isdigit() and int(words_raw) != size:
                continue
            desc = _clean_name(row[3])
            if not desc or "reserved" in desc.lower():
                continue
            unit = _norm_unit(row[4])
            points.append(MeterPoint(addr, 3, desc, dtype, size=size, unit=unit))
    return _dedupe_and_sort(points)


def extract_profile_points(root: Path, spec: MeterProfileSpec) -> tuple[MeterPoint, ...]:
    src = root / spec.source_rel
    if not src.is_file():
        raise FileNotFoundError(f"Missing archived source: {src}")
    if spec.source_sha256:
        actual = _sha256_file(src)
        if actual != spec.source_sha256:
            raise ValueError(f"SHA-256 mismatch for {spec.source_rel}: {actual}")

    if spec.vendor == "ORNO":
        return _parse_orno(src)
    if spec.vendor == "Kamstrup":
        return _parse_kamstrup(src, extended_803=(spec.range_name == "MULTICAL_803_Extended"))
    if spec.vendor == "DENT":
        return _parse_dent_ps3037(src)
    if spec.vendor == "Hager":
        return _parse_hager(src, spec.range_name)
    if spec.vendor == "PhoenixContact":
        return _parse_phoenix_em375(src)
    if spec.vendor == "CarloGavazzi":
        return _parse_cg_wm50(src)
    if spec.vendor == "Shelly":
        return _parse_shelly_switch(src)
    if spec.vendor == "Socomec":
        return _parse_socomec_html(src)
    raise ValueError(f"Unsupported meter vendor: {spec.vendor}")


class MetersPqEngine:
    """Deterministic generator for Wave 4 Energy, Thermal & PQ Meter definitions."""

    def __init__(self, root: Path) -> None:
        self.root = root

    def generate_all(self, output_root: Path | None = None) -> dict[str, Path]:
        target_root = output_root or (self.root / "production")
        generated: dict[str, Path] = {}
        gen = Generator()
        category_map = {"MET": "Meter", "OTH": "Other"}

        for spec in METER_SPECS:
            points = extract_profile_points(self.root, spec)
            if not points:
                raise ValueError(f"No points extracted for {spec.vendor}/{spec.range_name}")
            rows: list[dict[str, Any]] = []
            for pt in points:
                coef_a = (
                    f"{pt.gain:.6f}".rstrip("0").rstrip(".")
                    if pt.gain != int(pt.gain)
                    else str(int(pt.gain))
                )
                rows.append(
                    {
                        "Info1": str(pt.fc),
                        "Info2": str(pt.address),
                        "Info3": pt.dtype,
                        "Info4": "",
                        "Name": pt.name,
                        "Tag": pt.tag,
                        "CoefA": coef_a,
                        "CoefB": "0",
                        "Unit": pt.unit,
                        "Action": "0",
                    }
                )
            cfg = CSVHeaderConfig(
                manufacturer=spec.vendor,
                model=spec.range_name,
                protocol="Modbus",
                category=category_map.get(spec.eq_type, "Meter"),
            )
            range_dir = target_root / spec.vendor / spec.range_name
            sunpm_dir = range_dir / "WebdynSunPM"
            sun_dir = range_dir / "WebdynSun"
            sunpm_dir.mkdir(parents=True, exist_ok=True)
            sun_dir.mkdir(parents=True, exist_ok=True)

            csv_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.csv"
            csv_path = sunpm_dir / csv_name
            with TemporaryDirectory() as tmp_dir:
                tmp_csv = Path(tmp_dir) / csv_name
                gen.write_output_csv(tmp_csv, rows, config=cfg)
                with staged_bytes_output(str(csv_path)) as fp:
                    fp.write(tmp_csv.read_bytes())

            src_path = self.root / spec.source_rel
            src_bytes = src_path.read_bytes()
            versions_path = range_dir / "VERSIONS.json"
            versions_payload = {
                "schema_version": "1.0",
                "manufacturer": spec.vendor,
                "range": spec.range_name,
                "sources": [
                    {
                        "filename": src_path.name,
                        "size_bytes": len(src_bytes),
                        "sha256": hashlib.sha256(src_bytes).hexdigest(),
                    }
                ],
                "description": spec.description,
            }
            with staged_text_output(str(versions_path)) as fp:
                fp.write(json.dumps(versions_payload, indent=2) + "\n")

            ini_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.ini"
            ini_path = sun_dir / ini_name
            with TemporaryDirectory() as tmp_ini_dir:
                tmp_ini = Path(tmp_ini_dir) / ini_name
                convert_sunpm_csv_to_webdynsun_ini(csv_path, tmp_ini)
                with staged_bytes_output(str(ini_path)) as fp:
                    fp.write(tmp_ini.read_bytes())

            update_range_versions(range_dir)
            generated[f"{spec.vendor}/{spec.range_name}"] = csv_path
        return generated
