"""Certified HVAC, heat pump and environmental sensor Modbus engines.

Covers primary manufacturer documentation archived in ``sources/``:
- Stiebel Eltron ISG Modbus TCP/IP (``StiebelEltron_ISG_Modbus.pdf``):
  WPM heat pumps, LWZ/LWA integral ventilation units, WPM G (WPE-I 33-87 H 400).
- NIBE S-Series Modbus TCP/IP (``NIBE_Modbus_S_Series_M12676EN.pdf``):
  S1155/S1255, F2040, SMO S40.
- Systemair SAVECair (``Systemair_SAVECair_Modbus_Variable_List.pdf``):
  SAVECair ventilation controllers (3x Input / 4x Holding, 0-based PDU).
- E+E Elektronik EE210 (``EE210_User_Manual.pdf``):
  EE210_Float32 (CDAB, verified by Tab. 6 frame ``F2 03 00 19 00 02``) and
  EE210_Int16 (scaled 1:100 at ``0x12C..0x134``).
"""

from __future__ import annotations

import hashlib
import json
import re
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any, NamedTuple

import pdfplumber

from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
from DefFileGenerator.io_utils import staged_bytes_output, staged_text_output
from DefFileGenerator.versioning import update_range_versions
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini


class HvacPoint(NamedTuple):
    address: int
    fc: int
    name: str
    dtype: str
    size: int = 1
    gain: float = 1.0
    unit: str = ""
    tag: str = ""


class HvacProfileSpec(NamedTuple):
    vendor: str
    range_name: str
    eq_type: str
    source_rel: str
    source_sha256: str
    source_bytes: int
    port: str
    baudrate: str
    parity: str
    stop_bit: str
    endianness: str
    description: str


HVAC_PROFILE_SPECS: tuple[HvacProfileSpec, ...] = (
    HvacProfileSpec(
        vendor="StiebelEltron",
        range_name="ISG_WPM_HeatPump",
        eq_type="OTH",
        source_rel="sources/StiebelEltron/StiebelEltron_ISG_Modbus.pdf",
        source_sha256="626542e93db20296a5215d5a1fbd7e895d00fb3b2732d107dee42b77eda5a2fc",
        source_bytes=5_091_367,
        port="ETH1",
        baudrate="502",
        parity="NONE",
        stop_bit="1",
        endianness="ABCD",
        description="Stiebel Eltron ISG Modbus TCP/IP WPM Heat Pump",
    ),
    HvacProfileSpec(
        vendor="StiebelEltron",
        range_name="ISG_LWZ_Ventilation",
        eq_type="OTH",
        source_rel="sources/StiebelEltron/StiebelEltron_ISG_Modbus.pdf",
        source_sha256="626542e93db20296a5215d5a1fbd7e895d00fb3b2732d107dee42b77eda5a2fc",
        source_bytes=5_091_367,
        port="ETH1",
        baudrate="502",
        parity="NONE",
        stop_bit="1",
        endianness="ABCD",
        description="Stiebel Eltron ISG Modbus TCP/IP LWZ/LWA Ventilation",
    ),
    HvacProfileSpec(
        vendor="StiebelEltron",
        range_name="ISG_WPM_G_HeatPump",
        eq_type="OTH",
        source_rel="sources/StiebelEltron/StiebelEltron_ISG_Modbus.pdf",
        source_sha256="626542e93db20296a5215d5a1fbd7e895d00fb3b2732d107dee42b77eda5a2fc",
        source_bytes=5_091_367,
        port="ETH1",
        baudrate="502",
        parity="NONE",
        stop_bit="1",
        endianness="ABCD",
        description="Stiebel Eltron ISG Modbus TCP/IP WPM G (WPE-I)",
    ),
    HvacProfileSpec(
        vendor="NIBE",
        range_name="S1155_S1255_HeatPump",
        eq_type="OTH",
        source_rel="sources/NIBE/NIBE_Modbus_S_Series_M12676EN.pdf",
        source_sha256="132820fb83849019ecd60bca7bf5e9133de8cfb36ad0746a99c6356aeb22e650",
        source_bytes=1_165_491,
        port="ETH1",
        baudrate="502",
        parity="NONE",
        stop_bit="1",
        endianness="ABCD",
        description="NIBE S1155/S1255 Ground Source Heat Pump (M12676EN)",
    ),
    HvacProfileSpec(
        vendor="NIBE",
        range_name="F2040_HeatPump",
        eq_type="OTH",
        source_rel="sources/NIBE/NIBE_Modbus_S_Series_M12676EN.pdf",
        source_sha256="132820fb83849019ecd60bca7bf5e9133de8cfb36ad0746a99c6356aeb22e650",
        source_bytes=1_165_491,
        port="ETH1",
        baudrate="502",
        parity="NONE",
        stop_bit="1",
        endianness="ABCD",
        description="NIBE F2040 Air/Water Heat Pump via S-Series (M12676EN)",
    ),
    HvacProfileSpec(
        vendor="NIBE",
        range_name="SMO_S40_Controller",
        eq_type="COM",
        source_rel="sources/NIBE/NIBE_Modbus_S_Series_M12676EN.pdf",
        source_sha256="132820fb83849019ecd60bca7bf5e9133de8cfb36ad0746a99c6356aeb22e650",
        source_bytes=1_165_491,
        port="ETH1",
        baudrate="502",
        parity="NONE",
        stop_bit="1",
        endianness="ABCD",
        description="NIBE SMO S40 Control Module (M12676EN)",
    ),
    HvacProfileSpec(
        vendor="Systemair",
        range_name="SAVECair_Ventilation",
        eq_type="OTH",
        source_rel="sources/Systemair/Systemair_SAVECair_Modbus_Variable_List.pdf",
        source_sha256="c845c0f67d462315f655d03174c0ac33e3f101ecfac693340f7c136253164c32",
        source_bytes=170_622,
        port="RS485",
        baudrate="9600",
        parity="NONE",
        stop_bit="1",
        endianness="ABCD",
        description="Systemair SAVECair Ventilation Unit (Modbus RTU/TCP)",
    ),
    HvacProfileSpec(
        vendor="EE_Elektronik",
        range_name="EE210_Float32",
        eq_type="SEN",
        source_rel="sources/EE_Elektronik/EE210_User_Manual.pdf",
        source_sha256="8a8a48229ebf53ba5e3c441c758e0181311069384e8e102c067314a180f9f8ce",
        source_bytes=3_902_310,
        port="RS485",
        baudrate="9600",
        parity="EVEN",
        stop_bit="1",
        endianness="CDAB",
        description="E+E Elektronik EE210 Humidity & Temperature Sensor (FLOAT32)",
    ),
    HvacProfileSpec(
        vendor="EE_Elektronik",
        range_name="EE210_Int16",
        eq_type="SEN",
        source_rel="sources/EE_Elektronik/EE210_User_Manual.pdf",
        source_sha256="8a8a48229ebf53ba5e3c441c758e0181311069384e8e102c067314a180f9f8ce",
        source_bytes=3_902_310,
        port="RS485",
        baudrate="9600",
        parity="EVEN",
        stop_bit="1",
        endianness="ABCD",
        description="E+E Elektronik EE210 Humidity & Temperature Sensor (INT16 1:100)",
    ),
)


def _clean_cell(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def _clean_name(raw: str, max_len: int = 64) -> str:
    txt = re.sub(r"\s+", " ", raw).strip()
    txt = txt.replace(";", ",").replace("\n", " ")
    if len(txt) > max_len:
        txt = txt[:max_len].rstrip(" ,-_")
    return txt


def _norm_unit(raw: str) -> str:
    txt = raw.strip()
    if txt in {"", "-", "--", "—", "none", "N/A"}:
        return ""
    txt = txt.replace("°C", "degC").replace("°F", "degF").replace("m³", "m3")
    return Generator.sanitize_unit(txt)


def _verify_source(root: Path, spec: HvacProfileSpec) -> Path:
    path = root / spec.source_rel
    if not path.is_file():
        raise FileNotFoundError(f"Missing archived source: {path}")
    raw = path.read_bytes()
    digest = hashlib.sha256(raw).hexdigest()
    if digest != spec.source_sha256:
        raise ValueError(
            f"SHA-256 mismatch for {spec.source_rel}: got {digest}, expected {spec.source_sha256}"
        )
    return path


def _dedupe_and_sort(points: list[HvacPoint]) -> tuple[HvacPoint, ...]:
    """Keep unique (fc, address) points, preventing multi-register overlaps."""
    by_fc_addr: dict[tuple[int, int], HvacPoint] = {}
    used_names: set[str] = set()
    for pt in sorted(points, key=lambda p: (p.fc, p.address, p.name)):
        if pt.address < 0 or pt.address > 65535:
            continue
        if (pt.fc, pt.address) in by_fc_addr:
            continue
        # Ensure no overlap with previous multi-word register on same FC
        overlap = False
        for offset in range(1, pt.size):
            if (pt.fc, pt.address + offset) in by_fc_addr:
                overlap = True
                break
        if any(
            existing.fc == pt.fc
            and existing.address < pt.address < existing.address + existing.size
            for existing in by_fc_addr.values()
        ):
            overlap = True
        if overlap:
            continue
        name = pt.name
        if name in used_names:
            name = f"{name[:55]}_{pt.address}"
        used_names.add(name)
        by_fc_addr[(pt.fc, pt.address)] = pt._replace(name=name)
    return tuple(by_fc_addr.values())


# ---------------------------------------------------------------------------
# Stiebel Eltron ISG Extractor (pp. 26-43, 1-based -> addr - 1)
# ---------------------------------------------------------------------------
_ISG_TYPE_MAP: dict[str, tuple[str, float]] = {
    "2": ("I16", 0.1),
    "6": ("U16", 1.0),
    "7": ("I16", 0.01),
    "8": ("U16", 1.0),
}


def _parse_isg_wpm_and_lwz(pdf_path: Path, profile: str) -> tuple[HvacPoint, ...]:
    """Parse ISG English text lines (pp. 26-38). ISG addresses are 1-based (p. 26)."""
    points: list[HvacPoint] = []
    if profile == "ISG_WPM_HeatPump":
        page_indices = list(range(25, 34)) + [36, 37]
    else:
        page_indices = list(range(33, 38))

    # Matches: "<addr> <name_and_marks...> <dtype in 2,6,7,8> [optional unit] <r/w or r> [optional coding]"
    line_re = re.compile(
        r"^(\d{1,4})\s+(.+?)\s+([2678])\s+(?:(°C|°F|%|bar|l/min|m³/h|m3/h|kWh|MWh|Hz|h|l|K|A|V|W)\s+)?(r/w|r|w)(?:\s+.*)?$"
    )
    current_fc = 4

    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in page_indices:
            text = pdf.pages[pno].extract_text() or ""
            for raw_ln in text.splitlines():
                ln = _clean_cell(raw_ln)
                if not ln:
                    continue
                low = ln.lower()
                if "read input register" in low:
                    current_fc = 4
                    continue
                if "read/write holding register" in low or "read/ write holding register" in low:
                    current_fc = 3
                    continue
                m = line_re.match(ln)
                if not m:
                    continue
                isg_addr = int(m.group(1))
                # Page 34 (pno=33) splits WPM (>=3500) and LWZ (<1000); Page 37 (pno=36) has WPM-only 4001-4999
                if profile == "ISG_WPM_HeatPump" and pno == 33 and isg_addr < 1000:
                    continue
                if profile == "ISG_LWZ_Ventilation" and pno == 33 and isg_addr >= 3500:
                    continue
                if profile == "ISG_LWZ_Ventilation" and pno == 36 and 4001 <= isg_addr <= 4999:
                    continue

                body = m.group(2)
                # Strip trailing min/max/step numeric bounds and "x" availability columns
                body = re.sub(r"(?:\s+(?:-?\d+(?:\.\d+)?°?|OFF/|x|\(x\)))+$", "", body).strip()
                body = re.sub(r"\s+(?:x|\(x\))(?:\s+(?:x|\(x\)))*$", "", body).strip()
                if not body or body.lower().startswith("modbus"):
                    continue

                dtype, gain = _ISG_TYPE_MAP[m.group(3)]
                unit = _norm_unit(m.group(4) or "")
                wr = m.group(5).lower()
                fc = 3 if "w" in wr else current_fc
                tag = "TEMP_AMB" if isg_addr == 507 or body.upper() == "OUTSIDE TEMPERATURE" else ""
                points.append(
                    HvacPoint(
                        address=isg_addr - 1,
                        fc=fc,
                        name=_clean_name(body),
                        dtype=dtype,
                        size=1,
                        gain=gain,
                        unit=unit,
                        tag=tag,
                    )
                )
    return _dedupe_and_sort(points)


def _parse_isg_wpm_g(pdf_path: Path) -> tuple[HvacPoint, ...]:
    """Parse WPM G (pp. 41-43, 1-based -> addr - 1)."""
    points: list[HvacPoint] = []
    line_re = re.compile(
        r"^([34]\d{4})\s+(\d{4})\s+(?:(?:\d{4})\s+){0,5}(?:(100|10|1|boolean)\s+)?(?:(°C|°F|%|bar|kWh|MWh|Hz|h|K|A|V|W|boolean)\s+)?(.+)$"
    )
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in range(40, 43):
            text = pdf.pages[pno].extract_text() or ""
            for raw_ln in text.splitlines():
                ln = _clean_cell(raw_ln)
                m = line_re.match(ln)
                if not m:
                    continue
                mb_raw = m.group(1)
                prim_addr = int(m.group(2))
                fac_raw = (m.group(3) or "").lower()
                unit_raw = m.group(4) or ""
                name_raw = _clean_name(m.group(5))
                if name_raw.lower().startswith("boolean "):
                    fac_raw = "boolean"
                    unit_raw = ""
                    name_raw = _clean_name(name_raw[8:])
                if unit_raw.lower() == "boolean":
                    fac_raw = "boolean"
                    unit_raw = ""
                if not name_raw or name_raw[0].isdigit():
                    continue
                fc = 3 if mb_raw.startswith("4") else 4
                if fac_raw == "boolean" or fac_raw == "":
                    dtype, gain = ("U16", 1.0) if fac_raw == "boolean" else ("I16", 1.0)
                elif fac_raw == "10":
                    dtype, gain = "I16", 0.1
                elif fac_raw == "100":
                    dtype, gain = "I16", 0.01
                else:
                    dtype, gain = "I16", 1.0
                tag = "TEMP_AMB" if prim_addr == 6100 else ""
                points.append(
                    HvacPoint(
                        address=prim_addr - 1,
                        fc=fc,
                        name=name_raw,
                        dtype=dtype,
                        size=1,
                        gain=gain,
                        unit=_norm_unit(unit_raw),
                        tag=tag,
                    )
                )
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# NIBE S-Series Extractor (M12676EN)
# ---------------------------------------------------------------------------
_NIBE_TYPE_MAP: dict[str, tuple[str, int]] = {
    "s16": ("I16", 1),
    "u16": ("U16", 1),
    "s8": ("I16", 1),
    "u8": ("U16", 1),
    "s32": ("I32", 2),
    "u32": ("U32", 2),
}


def _parse_nibe_profile(pdf_path: Path, profile: str) -> tuple[HvacPoint, ...]:
    """Parse NIBE S-Series tables (pp. 8-14) for a specific model + Common registers."""
    target_headings = {
        "S1155_S1255_HeatPump": ("NIBE S1155/S1255", "NIBES1155/S1255"),
        "F2040_HeatPump": ("NIBE F2040", "NIBEF2040"),
        "SMO_S40_Controller": ("NIBE SMOS40", "NIBESMOS40"),
    }[profile]
    points: list[HvacPoint] = []

    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in range(7, 15):
            page_text = pdf.pages[pno].extract_text() or ""
            tbls = pdf.pages[pno].extract_tables()
            # Map each page in 8..14 to its sections carefully:
            for tbl in tbls:
                if not tbl or not tbl[0]:
                    continue
                hdr = [_clean_cell(c).lower() for c in tbl[0]]
                if "function" not in hdr or "id" not in hdr:
                    continue
                # Determine which section this table belongs to
                first_fn = _clean_cell(tbl[1][0]) if len(tbl) > 1 and tbl[1] else ""
                active = False
                if any(t in page_text for t in target_headings) and pno in (7, 8, 11):
                    # Check if this table is specifically for our model (not another model on same page)
                    if profile == "SMO_S40_Controller" and "Outdoortemperature(BT1)" in first_fn:
                        active = True
                    elif profile == "S1155_S1255_HeatPump" and pno == 7:
                        active = True
                    elif profile == "F2040_HeatPump" and pno == 11:
                        active = True
                elif pno in (12, 13):
                    # Common registers (p13..p14 before Accessories)
                    active = True

                if not active:
                    continue
                for row in tbl[1:]:
                    if not row or len(row) < 7:
                        continue
                    fn = _clean_cell(row[0])
                    id_raw = _clean_cell(row[1])
                    reg_type = _clean_cell(row[2]).lower()
                    sz_raw = _clean_cell(row[3]).lower()
                    unit_raw = _clean_cell(row[4])
                    fac_raw = _clean_cell(row[5])
                    if not re.fullmatch(r"\d+", id_raw):
                        continue
                    if sz_raw not in _NIBE_TYPE_MAP:
                        continue
                    if "fc04" in reg_type:
                        fc = 4
                    elif "fc03" in reg_type:
                        fc = 3
                    else:
                        continue
                    dtype, size = _NIBE_TYPE_MAP[sz_raw]
                    factor = float(fac_raw) if re.fullmatch(r"\d+(?:\.\d+)?", fac_raw) else 1.0
                    gain = 1.0 / factor if factor != 0 else 1.0
                    tag = "TEMP_AMB" if id_raw == "1" and "Outdoor" in fn else ""
                    points.append(
                        HvacPoint(
                            address=int(id_raw),
                            fc=fc,
                            name=_clean_name(fn),
                            dtype=dtype,
                            size=size,
                            gain=gain,
                            unit=_norm_unit(unit_raw),
                            tag=tag,
                        )
                    )
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# Systemair SAVECair Extractor (0-based 3x/4x PDU)
# ---------------------------------------------------------------------------
def _parse_systemair_savecair(pdf_path: Path) -> tuple[HvacPoint, ...]:
    """Parse Systemair SAVECair Modbus Variable List (pp. 2-19)."""
    points: list[HvacPoint] = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in range(1, len(pdf.pages)):
            for tbl in pdf.pages[pno].extract_tables():
                if not tbl or not tbl[0]:
                    continue
                hdr = [_clean_cell(c).lower() for c in tbl[0]]
                if not any("symbolic" in h for h in hdr):
                    continue
                idx_name = 0
                idx_reg = next(
                    (i for i, h in enumerate(hdr) if "register" in h and "number" in h), 1
                )
                idx_type = next((i for i, h in enumerate(hdr) if "modbus" in h), 2)
                idx_min = next((i for i, h in enumerate(hdr) if h == "min"), 3)
                idx_desc = next((i for i, h in enumerate(hdr) if "description" in h), None)
                idx_fac = next((i for i, h in enumerate(hdr) if "factor" in h), None)
                if idx_fac is None:
                    continue
                for row in tbl[1:]:
                    if not row or len(row) <= idx_fac:
                        continue
                    sym = _clean_cell(row[idx_name])
                    reg_raw = _clean_cell(row[idx_reg])
                    m = re.fullmatch(r"([34])x(\d+)", reg_raw)
                    if not m:
                        continue
                    fc = 4 if m.group(1) == "3" else 3
                    addr = int(m.group(2))
                    reg_kind = _clean_cell(row[idx_type]).lower()
                    if "input" in reg_kind:
                        fc = 4
                    elif "holding" in reg_kind:
                        fc = 3
                    min_raw = _clean_cell(row[idx_min])
                    dtype = "I16" if min_raw.startswith("-") else "U16"
                    fac_raw = _clean_cell(row[idx_fac]).replace(",", ".")
                    try:
                        gain = float(fac_raw) if fac_raw else 1.0
                    except ValueError:
                        gain = 1.0
                    desc = (
                        _clean_cell(row[idx_desc])
                        if idx_desc is not None and idx_desc < len(row)
                        else ""
                    )
                    label = desc if desc and len(desc) >= 6 else sym
                    unit = ""
                    if (
                        sym.endswith(("OAT", "SAT", "RAT", "EAT", "FPT", "ECT", "EFT", "OHT"))
                        or "_TEMP" in sym
                        or "temperature sensor" in label.lower()
                    ):
                        unit = "degC"
                    elif (
                        sym.endswith(("RHS", "RH_HIGHEST")) or "relative humidity" in label.lower()
                    ):
                        unit = "%"
                    elif "co2" in sym.lower() and (
                        "sensor" in label.lower()
                        or "highest" in label.lower()
                        or "sp" in sym.lower()
                    ):
                        unit = "ppm"
                    tag = "TEMP_AMB" if sym == "REG_SENSOR_OAT" else ""
                    points.append(
                        HvacPoint(
                            address=addr,
                            fc=fc,
                            name=_clean_name(f"{sym}: {label}" if desc and desc != sym else sym),
                            dtype=dtype,
                            size=1,
                            gain=gain,
                            unit=unit,
                            tag=tag,
                        )
                    )
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# E+E Elektronik EE210 (verified Tab. 5 & Tab. 6, pp. 17-18)
# ---------------------------------------------------------------------------
_EE210_FLOAT32_POINTS: tuple[HvacPoint, ...] = (
    HvacPoint(0x19, 3, "Temperature", "F32", size=2, gain=1.0, unit="degC", tag="TEMP_AMB"),
    HvacPoint(0x1B, 3, "Relative humidity", "F32", size=2, gain=1.0, unit="%", tag="HUMIDITY"),
    HvacPoint(0x1D, 3, "Water vapour partial pressure", "F32", size=2, gain=1.0, unit="mbar"),
    HvacPoint(0x1F, 3, "Dew point temperature", "F32", size=2, gain=1.0, unit="degC"),
    HvacPoint(0x21, 3, "Wet bulb temperature", "F32", size=2, gain=1.0, unit="degC"),
    HvacPoint(0x23, 3, "Absolute humidity", "F32", size=2, gain=1.0, unit="g/m3"),
    HvacPoint(0x25, 3, "Mixing ratio", "F32", size=2, gain=1.0, unit="g/kg"),
    HvacPoint(0x27, 3, "Specific enthalpy", "F32", size=2, gain=1.0, unit="kJ/kg"),
    HvacPoint(0x29, 3, "Frost point temperature", "F32", size=2, gain=1.0, unit="degC"),
)

_EE210_INT16_POINTS: tuple[HvacPoint, ...] = (
    HvacPoint(0x12C, 3, "Temperature", "I16", size=1, gain=0.01, unit="degC", tag="TEMP_AMB"),
    HvacPoint(0x12D, 3, "Relative humidity", "I16", size=1, gain=0.01, unit="%", tag="HUMIDITY"),
    HvacPoint(0x12E, 3, "Water vapour partial pressure", "I16", size=1, gain=0.01, unit="mbar"),
    HvacPoint(0x12F, 3, "Dew point temperature", "I16", size=1, gain=0.01, unit="degC"),
    HvacPoint(0x130, 3, "Wet bulb temperature", "I16", size=1, gain=0.01, unit="degC"),
    HvacPoint(0x131, 3, "Absolute humidity", "I16", size=1, gain=0.01, unit="g/m3"),
    HvacPoint(0x132, 3, "Mixing ratio", "I16", size=1, gain=0.01, unit="g/kg"),
    HvacPoint(0x133, 3, "Specific enthalpy", "I16", size=1, gain=0.01, unit="kJ/kg"),
    HvacPoint(0x134, 3, "Frost point temperature", "I16", size=1, gain=0.01, unit="degC"),
)


def extract_profile_points(root: Path, spec: HvacProfileSpec) -> tuple[HvacPoint, ...]:
    src = _verify_source(root, spec)
    if spec.vendor == "StiebelEltron":
        if spec.range_name == "ISG_WPM_G_HeatPump":
            return _parse_isg_wpm_g(src)
        return _parse_isg_wpm_and_lwz(src, spec.range_name)
    if spec.vendor == "NIBE":
        return _parse_nibe_profile(src, spec.range_name)
    if spec.vendor == "Systemair":
        return _parse_systemair_savecair(src)
    if spec.vendor == "EE_Elektronik":
        return _EE210_FLOAT32_POINTS if spec.range_name == "EE210_Float32" else _EE210_INT16_POINTS
    raise ValueError(f"Unsupported HVAC/sensor vendor: {spec.vendor}")


class HvacSensorsEngine:
    """Deterministic generator for Wave 5 HVAC, heat pump and sensor definitions."""

    def __init__(self, root: Path) -> None:
        self.root = root

    def generate_all(self, output_root: Path | None = None) -> dict[str, Path]:
        target_root = output_root or (self.root / "production")
        generated: dict[str, Path] = {}
        gen = Generator()
        for spec in HVAC_PROFILE_SPECS:
            points = extract_profile_points(self.root, spec)
            if not points:
                raise ValueError(f"No points extracted for {spec.vendor}/{spec.range_name}")
            rows: list[dict[str, Any]] = []
            for pt in points:
                info4 = spec.endianness if pt.size >= 2 and spec.endianness != "ABCD" else ""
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
                        "Info4": info4,
                        "Name": pt.name,
                        "Tag": pt.tag,
                        "CoefA": coef_a,
                        "CoefB": "0",
                        "Unit": pt.unit,
                        "Action": "0",
                    }
                )
            category_map = {"SEN": "Sensor", "COM": "Gateway", "OTH": "Other"}
            cfg = CSVHeaderConfig(
                manufacturer=spec.vendor,
                model=spec.range_name,
                protocol="Modbus",
                category=category_map.get(spec.eq_type, "Other"),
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

            versions_path = range_dir / "VERSIONS.json"
            versions_payload = {
                "schema_version": "1.0",
                "manufacturer": spec.vendor,
                "range": spec.range_name,
                "sources": [
                    {
                        "filename": Path(spec.source_rel).name,
                        "size_bytes": spec.source_bytes,
                        "sha256": spec.source_sha256,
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
