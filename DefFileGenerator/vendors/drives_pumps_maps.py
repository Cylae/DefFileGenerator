"""Certified VFD, Motor Drive, Ventilation & Chint CPS definitions (Wave 5).

Covers primary manufacturer documentation archived in ``sources/``:
- Danfoss VLT FC Series (``Danfoss_VLT_Modbus_RTU_MG92B102.pdf``)
- ABB ACS580 Standard Control Program EFB (``ABB_ACS580_Firmware_Manual.pdf``)
- Mitsubishi Electric FR-E800 (``Mitsubishi_FR_E800_Communication_Manual.pdf``)
- Systemair SAVE Classic (``Systemair_SAVE_Modbus_Variable_List.pdf``, 1-based addr - 1)
- Chint Power Systems CPS 50-60kW, 100-125kW, 275kW (3 official PDF specs)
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


class DrivePoint(NamedTuple):
    address: int
    fc: int
    name: str
    dtype: str
    size: int = 1
    gain: float = 1.0
    unit: str = ""
    tag: str = ""


class DriveProfileSpec(NamedTuple):
    vendor: str
    range_name: str
    eq_type: str
    source_rel: str
    description: str


DRIVE_SPECS: tuple[DriveProfileSpec, ...] = (
    DriveProfileSpec(
        "Danfoss",
        "VLT_FC_Series",
        "OTH",
        "sources/Danfoss/Danfoss_VLT_Modbus_RTU_MG92B102.pdf",
        "Danfoss VLT FC Series Frequency Converter (Modbus RTU MG92B102)",
    ),
    DriveProfileSpec(
        "ABB",
        "ACS580_Drive",
        "OTH",
        "sources/ABB/ABB_ACS580_Firmware_Manual.pdf",
        "ABB ACS580 General Purpose Drive EFB (ABB Drives / DCU Profile)",
    ),
    DriveProfileSpec(
        "MitsubishiElectric",
        "FR_E800_VFD",
        "OTH",
        "sources/MitsubishiElectric/Mitsubishi_FR_E800_Communication_Manual.pdf",
        "Mitsubishi Electric FR-E800 Inverter (Modbus RTU/TCP)",
    ),
    DriveProfileSpec(
        "Systemair",
        "SAVE_Classic_Ventilation",
        "OTH",
        "sources/Systemair/Systemair_SAVE_Modbus_Variable_List.pdf",
        "Systemair SAVE Classic Ventilation Unit (Rev 29)",
    ),
    DriveProfileSpec(
        "Chint",
        "CPS_50_60K",
        "INV",
        "sources/Chint/Chint-50-60kW-Modbus-Map-Spec.pdf",
        "Chint CPS 50-60kW Three-Phase PV Inverter (FC 04)",
    ),
    DriveProfileSpec(
        "Chint",
        "CPS_100_125K",
        "INV",
        "sources/Chint/Chint-100kW125kW_1500V-CPS.pdf",
        "Chint CPS 100kW/125kW 1500V PV Inverter (FC 04)",
    ),
    DriveProfileSpec(
        "Chint",
        "CPS_275K_12Boost",
        "INV",
        "sources/Chint/Chint-275kW_12Boost-CPS-Inverter-Model-Data-Mapping-Specification-403X.pdf",
        "Chint CPS 275kW 12Boost PV Inverter (Model 403X, FC 04)",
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
    if txt in {"", "-", "--", "—", "/", "NULL"}:
        return ""
    txt = txt.replace("°C", "degC").replace("°F", "degF").replace("m³", "m3")
    return Generator.sanitize_unit(txt)


def _dedupe_and_sort(points: list[DrivePoint]) -> tuple[DrivePoint, ...]:
    by_fc_addr: dict[tuple[int, int], DrivePoint] = {}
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
# 1. Danfoss VLT FC Series (MG92B102.pdf, 0-based PDU, pp. 15 & 20-21)
# ---------------------------------------------------------------------------
_DANFOSS_VLT_POINTS: tuple[DrivePoint, ...] = (
    DrivePoint(2810, 3, "PCD Write Control Word (CTW)", "U16"),
    DrivePoint(2811, 3, "PCD Write Bus Reference (REF)", "I16"),
    DrivePoint(2910, 3, "PCD Read Status Word (STW)", "U16"),
    DrivePoint(2911, 3, "PCD Read Main Actual Value (MAV)", "I16"),
    DrivePoint(16029, 3, "Parameter 16-03 Status Word", "U16"),
    DrivePoint(16049, 3, "Parameter 16-05 Main Actual Value", "I16", unit="%", gain=0.01),
    DrivePoint(16099, 3, "Parameter 16-10 Power (kW)", "U32", size=2, gain=0.01, unit="kW"),
    DrivePoint(16119, 3, "Parameter 16-12 Motor Voltage", "U16", gain=0.1, unit="V"),
    DrivePoint(16129, 3, "Parameter 16-13 Frequency", "U16", gain=0.1, unit="Hz"),
    DrivePoint(16139, 3, "Parameter 16-14 Motor Current", "U32", size=2, gain=0.01, unit="A"),
    DrivePoint(16159, 3, "Parameter 16-16 Torque", "I16", gain=0.1, unit="Nm"),
    DrivePoint(16169, 3, "Parameter 16-17 Speed (RPM)", "I32", size=2, unit="rpm"),
    DrivePoint(16299, 3, "Parameter 16-30 DC Link Voltage", "U16", unit="V"),
    DrivePoint(16339, 3, "Parameter 16-34 Heatsink Temp", "I16", unit="degC"),
    DrivePoint(16599, 3, "Parameter 16-60 Digital Input", "U16"),
    DrivePoint(16899, 3, "Parameter 16-90 Alarm Word", "U32", size=2),
    DrivePoint(16919, 3, "Parameter 16-92 Warning Word", "U32", size=2),
)


# ---------------------------------------------------------------------------
# 2. ABB ACS580 EFB Holding Registers (Firmware Manual p. 591, 400001 -> 0)
# ---------------------------------------------------------------------------
_ACS580_EFB_POINTS: tuple[DrivePoint, ...] = (
    DrivePoint(0, 3, "EFB Control Word (CW 16bit)", "U16"),
    DrivePoint(1, 3, "EFB Reference 1 (Ref1 16bit)", "I16"),
    DrivePoint(2, 3, "EFB Reference 2 (Ref2 16bit)", "I16"),
    DrivePoint(3, 3, "EFB Status Word (SW 16bit)", "U16"),
    DrivePoint(4, 3, "EFB Actual Value 1 (Act1 16bit)", "I16"),
    DrivePoint(5, 3, "EFB Actual Value 2 (Act2 16bit)", "I16"),
    *(DrivePoint(6 + i, 3, f"EFB Data I/O {7 + i}", "I16") for i in range(8)),
    *(DrivePoint(89 + i, 3, f"EFB Error Code Register {400090 + i}", "U16") for i in range(11)),
)


# ---------------------------------------------------------------------------
# 3. Mitsubishi Electric FR-E800 (Communication Manual pp. 100-103, 40001 -> 0)
# ---------------------------------------------------------------------------
_FR_E800_POINTS: tuple[DrivePoint, ...] = (
    DrivePoint(7, 3, "Inverter status / control input command (extended)", "U16"),
    DrivePoint(8, 3, "Inverter status / control input command", "U16"),
    DrivePoint(9, 3, "Operation mode", "U16"),
    DrivePoint(13, 3, "Running frequency (RAM/EEPROM)", "U16", gain=0.01, unit="Hz"),
    DrivePoint(200, 3, "Monitor: Output frequency", "U16", gain=0.01, unit="Hz"),
    DrivePoint(201, 3, "Monitor: Output current", "U16", gain=0.01, unit="A"),
    DrivePoint(202, 3, "Monitor: Output voltage", "U16", gain=0.1, unit="V"),
    DrivePoint(204, 3, "Monitor: Frequency setting", "U16", gain=0.01, unit="Hz"),
    DrivePoint(205, 3, "Monitor: Running speed", "U16", unit="rpm"),
    DrivePoint(207, 3, "Monitor: Converter output voltage", "U16", gain=0.1, unit="V"),
    DrivePoint(213, 3, "Monitor: Output power", "U16", gain=0.01, unit="kW"),
    DrivePoint(214, 3, "Monitor: Input power", "U16", gain=0.01, unit="kW"),
    DrivePoint(224, 3, "Monitor: Cumulative energization time", "U16", unit="h"),
    DrivePoint(225, 3, "Monitor: Actual operation time", "U16", unit="h"),
    DrivePoint(250, 3, "Monitor: Cumulative power", "U16", unit="kWh"),
    DrivePoint(500, 3, "Fault history 1", "U16"),
    DrivePoint(501, 3, "Fault history 2", "U16"),
)


# ---------------------------------------------------------------------------
# 4. Systemair SAVE Classic (Rev 29, 1-based -> addr - 1)
# ---------------------------------------------------------------------------
def _parse_systemair_save(pdf_path: Path) -> tuple[DrivePoint, ...]:
    points: list[DrivePoint] = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in range(5, len(pdf.pages)):
            for tbl in pdf.pages[pno].extract_tables():
                if not tbl or not tbl[0]:
                    continue
                hdr = [_clean_cell(c).lower() for c in tbl[0]]
                if not any("symbolic" in h for h in hdr):
                    continue
                idx_reg = next((i for i, h in enumerate(hdr) if "adr" in h), None)
                idx_type = next((i for i, h in enumerate(hdr) if "modbus" in h), None)
                idx_min = next((i for i, h in enumerate(hdr) if h == "min"), None)
                idx_desc = next((i for i, h in enumerate(hdr) if "description" in h), None)
                if idx_reg is None or idx_type is None:
                    continue
                for row in tbl[1:]:
                    if not row or len(row) <= idx_reg:
                        continue
                    sym = _clean_cell(row[0])
                    adr_raw = _clean_cell(row[idx_reg])
                    if not sym or not re.fullmatch(r"\d+", adr_raw):
                        continue
                    addr = int(adr_raw) - 1
                    reg_type = _clean_cell(row[idx_type]).lower()
                    fc = 4 if "input" in reg_type or "04" in reg_type else 3
                    min_raw = (
                        _clean_cell(row[idx_min])
                        if idx_min is not None and idx_min < len(row)
                        else ""
                    )
                    dtype = "I16" if min_raw.startswith("-") else "U16"
                    desc = (
                        _clean_cell(row[idx_desc])
                        if idx_desc is not None and idx_desc < len(row)
                        else ""
                    )
                    label = _clean_name(f"{sym}: {desc}" if desc and desc != sym else sym)
                    points.append(DrivePoint(addr, fc, label, dtype, size=1))
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 5. Chint CPS Solar Inverters (50-60kW, 100-125kW, 275kW_12Boost)
# ---------------------------------------------------------------------------
def _parse_chint_cps(pdf_path: Path) -> tuple[DrivePoint, ...]:
    points: list[DrivePoint] = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in range(5, len(pdf.pages)):
            for tbl in pdf.pages[pno].extract_tables():
                for row in tbl:
                    if not row or len(row) < 8:
                        continue
                    start_raw = _clean_cell(row[0]).lower()
                    m_addr = re.fullmatch(r"0x([0-9a-f]{4})", start_raw)
                    if not m_addr:
                        continue
                    addr = int(m_addr.group(1), 16)
                    end_raw = _clean_cell(row[1]).lower()
                    m_end = re.fullmatch(r"0x([0-9a-f]{4})", end_raw)
                    size_raw = _clean_cell(row[2])
                    size = (
                        int(size_raw)
                        if size_raw.isdigit()
                        else (int(m_end.group(1), 16) - addr + 1 if m_end else 1)
                    )
                    if size not in (1, 2):
                        continue
                    rw = _clean_cell(row[3]).upper()
                    if "R" not in rw:
                        continue
                    name = _clean_name(_clean_cell(row[4]))
                    if not name or "reserve" in name.lower():
                        continue
                    t_raw = _clean_cell(row[5]).lower()
                    if "float" in t_raw:
                        dtype = "F32"
                        size = 2
                    elif (
                        "sint32" in t_raw or "int32" in t_raw or (size == 2 and "uint" not in t_raw)
                    ):
                        dtype = "I32" if ("sint" in t_raw or t_raw == "int32") else "U32"
                    elif "sint16" in t_raw or t_raw == "int16":
                        dtype = "I16"
                        size = 1
                    else:
                        dtype = "U16"
                        size = 1
                    scale_raw = _clean_cell(row[6])
                    try:
                        gain = (
                            float(scale_raw) if re.fullmatch(r"\d+(?:\.\d+)?", scale_raw) else 1.0
                        )
                    except ValueError:
                        gain = 1.0
                    unit = _norm_unit(_clean_cell(row[7]))
                    points.append(DrivePoint(addr, 4, name, dtype, size=size, gain=gain, unit=unit))
    return _dedupe_and_sort(points)


def extract_profile_points(root: Path, spec: DriveProfileSpec) -> tuple[DrivePoint, ...]:
    src = root / spec.source_rel
    if not src.is_file():
        raise FileNotFoundError(f"Missing archived source: {src}")
    if spec.vendor == "Danfoss":
        return _DANFOSS_VLT_POINTS
    if spec.vendor == "ABB":
        return _ACS580_EFB_POINTS
    if spec.vendor == "MitsubishiElectric":
        return _FR_E800_POINTS
    if spec.vendor == "Systemair":
        return _parse_systemair_save(src)
    if spec.vendor == "Chint":
        return _parse_chint_cps(src)
    raise ValueError(f"Unsupported Wave 5 vendor: {spec.vendor}")


class DrivesPumpsEngine:
    """Deterministic generator for Wave 5 VFD, Drive, Ventilation & Chint CPS definitions."""

    def __init__(self, root: Path) -> None:
        self.root = root

    def generate_all(self, output_root: Path | None = None) -> dict[str, Path]:
        target_root = output_root or (self.root / "production")
        generated: dict[str, Path] = {}
        gen = Generator()
        category_map = {"INV": "Inverter", "OTH": "Other"}

        for spec in DRIVE_SPECS:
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
