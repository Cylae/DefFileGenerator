"""Certified Solar, BESS & Hybrid Inverter Modbus definitions (Wave 3).

Covers primary manufacturer documentation archived in ``sources/``:
- AlphaESS STORION SMILE + T30 (``AlphaESS_SMILET30_Modbus_RTU_V123.pdf``):
  FC 03 Big-Endian holding/input telemetry & configuration registers.
- SMA Solar Technology (``SMA_Modbus-TI-en-22.xlsx``):
  17 distinct official device profiles (Sunny Boy, Sunny Tripower, Sunny Island,
  Sunny Boy Storage) with verified FIX0..FIX3/TEMP scaling and U32/S32/U64 types.
"""

from __future__ import annotations

import hashlib
import io
import json
import re
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any, NamedTuple

import openpyxl
import pdfplumber

from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
from DefFileGenerator.extractor import _check_excel_archive, _read_excel_data
from DefFileGenerator.io_utils import staged_bytes_output, staged_text_output
from DefFileGenerator.versioning import update_range_versions
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

_ALPHAESS_PDF = "sources/AlphaESS/AlphaESS_SMILET30_Modbus_RTU_V123.pdf"
_ALPHAESS_BYTES = 1_854_092
_ALPHAESS_SHA256 = "3911c2b307bc4f1e78c621e0e47966332e60aa3ba2712985ca928b1cb2caa2b8"

_SMA_XLSX = "sources/SMA/SMA_Modbus-TI-en-22.xlsx"
_SMA_BYTES = 266_584
_SMA_SHA256 = "cbd315ef834060c49a53fd8a5220eac75afbf9412882ad60fe8bcc3df66a9e96"


class SolarPoint(NamedTuple):
    address: int
    fc: int
    name: str
    dtype: str
    size: int = 1
    gain: float = 1.0
    unit: str = ""
    tag: str = ""


class SolarProfileSpec(NamedTuple):
    vendor: str
    range_name: str
    eq_type: str
    source_rel: str
    source_sha256: str
    source_bytes: int
    sheet_name: str = ""
    description: str = ""


SOLAR_BESS_SPECS: tuple[SolarProfileSpec, ...] = (
    SolarProfileSpec(
        vendor="AlphaESS",
        range_name="SMILE_T30",
        eq_type="BAT",
        source_rel=_ALPHAESS_PDF,
        source_sha256=_ALPHAESS_SHA256,
        source_bytes=_ALPHAESS_BYTES,
        description="AlphaESS STORION SMILE + T30 BESS (Modbus RTU V1.23)",
    ),
    SolarProfileSpec(
        "SMA",
        "STP_nn000TL_10",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "STP nn000TL-10, PKG 2.65",
        "SMA Sunny Tripower nn000TL-10 (PKG 2.65)",
    ),
    SolarProfileSpec(
        "SMA",
        "SB_nn00TL_21",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "SB nn00TL-21, PKG 2.81",
        "SMA Sunny Boy nn00TL-21 (PKG 2.81)",
    ),
    SolarProfileSpec(
        "SMA",
        "SB_n000TL_JP_22",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "SB n000TL-JP-22, PKG 2.62",
        "SMA Sunny Boy n000TL-JP-22 (PKG 2.62)",
    ),
    SolarProfileSpec(
        "SMA",
        "STP_nn000TLEE_10",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "STP nn000TLEE-10, PKG 2.5",
        "SMA Sunny Tripower nn000TLEE-10 (PKG 2.5)",
    ),
    SolarProfileSpec(
        "SMA",
        "SB_nn00TLST_21",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "SB nn00TLST-21, PKG 2.80",
        "SMA Sunny Boy nn00TLST-21 (PKG 2.80)",
    ),
    SolarProfileSpec(
        "SMA",
        "STP_nn000TL_US_10",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "STP nn000TL-US-10, PKG 2.82",
        "SMA Sunny Tripower nn000TL-US-10 (PKG 2.82)",
    ),
    SolarProfileSpec(
        "SMA",
        "SB_n000TL_US_22",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "SB n000TL-US-22, PKG 2.65",
        "SMA Sunny Boy n000TL-US-22 (PKG 2.65)",
    ),
    SolarProfileSpec(
        "SMA",
        "SI_30_80H_11",
        "BAT",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "SI 6.0-8.0H-11, PKG 3.1",
        "SMA Sunny Island 3.0M/4.4M/6.0H/8.0H-11 (PKG 3.1/3.2)",
    ),
    SolarProfileSpec(
        "SMA",
        "SB_3600_5000SE_10",
        "BAT",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "SB 3600-5000SE-10, PKG 2.4",
        "SMA Sunny Boy Smart Energy 3600-5000SE-10 (PKG 2.4)",
    ),
    SolarProfileSpec(
        "SMA",
        "STP_nn000TLEE_JP10_11",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "STP nn000TLEE-JP10_11, PKG 2.63",
        "SMA Sunny Tripower nn000TLEE-JP10_11 (PKG 2.63)",
    ),
    SolarProfileSpec(
        "SMA",
        "STP_nn000TL_30",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "STP nn000TL-30, PKG 2.80",
        "SMA Sunny Tripower nn000TL-30 (PKG 2.80)",
    ),
    SolarProfileSpec(
        "SMA",
        "SBn_n_1VL_40",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "SBn.n-1VL-40, PKG 2.05",
        "SMA Sunny Boy n.n-1VL-40 (PKG 2.05)",
    ),
    SolarProfileSpec(
        "SMA",
        "STP_nn000TL_JP_30",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "STP nn000TL-JP-30, PKG 1.00",
        "SMA Sunny Tripower nn000TL-JP-30 (PKG 1.00)",
    ),
    SolarProfileSpec(
        "SMA",
        "SBn_n_1SP_US_40",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "SBn.n-1SP-US-40, PKG 2.02",
        "SMA Sunny Boy n.n-1SP-US-40 (PKG 2.02)",
    ),
    SolarProfileSpec(
        "SMA",
        "SBS2_5_1VL_40",
        "BAT",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "SBS2.5-1VL-40, PKG 2.04",
        "SMA Sunny Boy Storage 2.5-1VL-40 (PKG 2.04)",
    ),
    SolarProfileSpec(
        "SMA",
        "STP_nn000TL_20",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "STP nn000TL-20, PKG 2.56",
        "SMA Sunny Tripower nn000TL-20 (PKG 2.56)",
    ),
    SolarProfileSpec(
        "SMA",
        "SBn_n_1AV_40",
        "INV",
        _SMA_XLSX,
        _SMA_SHA256,
        _SMA_BYTES,
        "SBn.n-1AV-40, PKG 1.02",
        "SMA Sunny Boy n.n-1AV-40 (PKG 1.02)",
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
    if txt in {
        "",
        "-",
        "--",
        "—",
        "/",
        "ENUM",
        "RAW",
        "FW",
        "HW",
        "REV",
        "DT",
        "TM",
        "IP4",
        "Duration",
    }:
        return ""
    txt = (
        txt.replace("°C", "degC").replace("°F", "degF").replace("W/m²", "W/m2").replace("m²", "m2")
    )
    return Generator.sanitize_unit(txt)


def _verify_source(root: Path, spec: SolarProfileSpec) -> Path:
    path = root / spec.source_rel
    if not path.is_file():
        raise FileNotFoundError(f"Missing archived source: {path}")
    raw = path.read_bytes()
    digest = hashlib.sha256(raw).hexdigest()
    if digest != spec.source_sha256:
        raise ValueError(
            f"SHA-256 mismatch for {spec.source_rel}: {digest} != {spec.source_sha256}"
        )
    return path


def _dedupe_and_sort(points: list[SolarPoint]) -> tuple[SolarPoint, ...]:
    by_fc_addr: dict[tuple[int, int], SolarPoint] = {}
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


# ---------------------------------------------------------------------------
# AlphaESS STORION SMILE + T30 Extractor (V1.23)
# ---------------------------------------------------------------------------
_SCALE_UNIT_RE = re.compile(
    r"^(\d+(?:\.\d+)?)\s*(%Pn/min|[A-Za-z%℃°Ω]+)?(?:/bit)?(?=$|example|Chargemode|Offset|\(|（|-\d)",
    re.I,
)

_ALPHAESS_UNIT_ALIASES: dict[str, str] = {
    "%pn/min": "%/min",
    "kwh": "kWh",
    "hz": "Hz",
    "h": "h",
    "minute": "min",
    "s": "s",
    "w": "W",
    "v": "V",
    "kω": "kOhm",
}


def _parse_alphaess_smile_t30(pdf_path: Path) -> tuple[SolarPoint, ...]:
    points: list[SolarPoint] = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in range(9, min(65, len(pdf.pages))):
            for tbl in pdf.pages[pno].extract_tables():
                for row in tbl:
                    if not row or len(row) < 6:
                        continue
                    addr_raw = _clean_cell(row[0]).upper()
                    m_addr = re.fullmatch(r"([0-9A-F]{4})H", addr_raw)
                    if not m_addr:
                        continue
                    addr = int(m_addr.group(1), 16)
                    var_raw = _clean_cell(row[1])
                    if not var_raw or "reserved" in var_raw.lower() or "resered" in var_raw.lower():
                        continue
                    # Extract English prefix before German translation when space-separated, or clean full string
                    name = _clean_name(var_raw)
                    rw = _clean_cell(row[2]).upper()
                    if "R" not in rw:
                        continue
                    fmt_raw = _clean_cell(row[3]).lower()
                    model_raw = _clean_cell(row[4]).lower()
                    unit_note = _clean_cell(row[5])

                    is_signed = "unsigned" not in model_raw and (
                        "short" in model_raw or "int" in model_raw
                    )
                    if "4 byte" in fmt_raw or ("int" in model_raw and "short" not in model_raw):
                        dtype = "I32" if is_signed else "U32"
                        size = 2
                    else:
                        dtype = "I16" if is_signed else "U16"
                        size = 1

                    gain = 1.0
                    unit = ""
                    m_sc = _SCALE_UNIT_RE.match(unit_note.replace(" ", ""))
                    if m_sc:
                        try:
                            val = float(m_sc.group(1))
                            if val > 0:
                                gain = val
                        except ValueError:
                            pass
                        raw_u = m_sc.group(2) or ""
                        raw_u = _ALPHAESS_UNIT_ALIASES.get(raw_u.lower(), raw_u)
                        unit = _norm_unit(raw_u)
                    elif "soc" in name.lower():
                        unit = "%"

                    tag = ""
                    if addr == 0x0102:
                        tag = "SOC"
                    elif addr == 0x0100:
                        tag = "U_BAT"
                    elif addr == 0x0101:
                        tag = "I_DC"
                    elif addr == 0x0126:
                        tag = "P_DC"

                    points.append(
                        SolarPoint(
                            address=addr,
                            fc=3,
                            name=name,
                            dtype=dtype,
                            size=size,
                            gain=gain,
                            unit=unit,
                            tag=tag,
                        )
                    )
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# SMA_Modbus-TI-en-22.xlsx Extractor
# ---------------------------------------------------------------------------
_SMA_DTYPE_MAP: dict[str, tuple[str, int]] = {
    "U16": ("U16", 1),
    "S16": ("I16", 1),
    "U32": ("U32", 2),
    "S32": ("I32", 2),
    "U64": ("U64", 4),
}

_SMA_FORMAT_SCALE: dict[str, float] = {
    "FIX0": 1.0,
    "FIX1": 0.1,
    "FIX2": 0.01,
    "FIX3": 0.001,
    "TEMP": 0.1,
}


def _parse_sma_xlsx_sheet(xlsx_path: Path, sheet_name: str) -> tuple[SolarPoint, ...]:
    points: list[SolarPoint] = []
    raw_bytes = _read_excel_data(str(xlsx_path))
    _check_excel_archive(raw_bytes)
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    try:
        ws = wb[sheet_name]
        for row in ws.iter_rows(min_row=3, values_only=True):
            if not row or len(row) < 6 or not isinstance(row[0], (int, float)):
                continue
            addr = int(row[0])
            desc_raw = str(row[1] or "").strip()
            if not desc_raw:
                continue
            # First line of multi-line ENUM description is the clean register name
            name = _clean_name(desc_raw.splitlines()[0].rstrip(":"))
            c2 = _clean_cell(row[2])
            c3 = _clean_cell(row[3])
            c4 = _clean_cell(row[4])
            if c3.upper() in _SMA_DTYPE_MAP:
                unit_raw, sma_type, sma_fmt = c2, c3.upper(), c4.upper()
            elif c2.upper() in _SMA_DTYPE_MAP:
                sma_type, sma_fmt, unit_raw = c2.upper(), c3.upper(), c4
            else:
                continue
            access = _clean_cell(row[5]).upper()

            if access == "WO":
                continue
            dtype, size = _SMA_DTYPE_MAP[sma_type]
            gain = _SMA_FORMAT_SCALE.get(sma_fmt, 1.0)
            unit = _norm_unit(unit_raw)
            if sma_fmt == "TEMP" and not unit:
                unit = "degC"
            points.append(
                SolarPoint(
                    address=addr,
                    fc=3,
                    name=name,
                    dtype=dtype,
                    size=size,
                    gain=gain,
                    unit=unit,
                )
            )
    finally:
        wb.close()
    return _dedupe_and_sort(points)


def extract_profile_points(root: Path, spec: SolarProfileSpec) -> tuple[SolarPoint, ...]:
    src = _verify_source(root, spec)
    if spec.vendor == "AlphaESS":
        return _parse_alphaess_smile_t30(src)
    if spec.vendor == "SMA":
        return _parse_sma_xlsx_sheet(src, spec.sheet_name)
    raise ValueError(f"Unsupported Solar/BESS vendor: {spec.vendor}")


class SolarBessEngine:
    """Deterministic generator for Wave 3 Solar, BESS & Hybrid definitions."""

    def __init__(self, root: Path) -> None:
        self.root = root

    def generate_all(self, output_root: Path | None = None) -> dict[str, Path]:
        target_root = output_root or (self.root / "production")
        generated: dict[str, Path] = {}
        gen = Generator()
        category_map = {"INV": "Inverter", "BAT": "Battery"}

        for spec in SOLAR_BESS_SPECS:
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
                category=category_map.get(spec.eq_type, "Inverter"),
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
