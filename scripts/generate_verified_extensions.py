#!/usr/bin/env python3
"""
Deterministic generator for newly added, official-source-verified equipment definitions.

Generates Apollo 5-Pillar compliant WebdynSunPM (.csv) and WebdynSun Classic (.ini)
definition pairs with synchronized `VERSIONS.json` and `sources/` provenance notes:
  1. Smappee / Infinity            (local official XLSX: Smappee Infinity Modbus registers)
  2. Fronius / SmartMeter_TS       (local official XLSX: Fronius Smart_Meter_Register_Map_Float)
  3. Eastron / SDM630_Modbus_V2    (official Eastron SDM630-Modbus V2 Protocol V1.4, FC04 F32)
  4. Shelly / Pro_3EM              (official Shelly Gen2/Pro Modbus TCP EM + EMData API, CDAB)
  5. KEBA / KeContact_P30          (official KEBA KeContact P30 Modbus TCP Programmer's Guide)
  6. Sigenergy / SigenStor_Plant_ESS (official Sigenergy Modbus Protocol EN V2.5-V2.9, ID 247)
"""

from __future__ import annotations

import csv
import shutil
import sys
from pathlib import Path
from typing import Any

import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from DefFileGenerator.def_gen import Generator  # noqa: E402
from DefFileGenerator.io_utils import staged_text_output  # noqa: E402
from DefFileGenerator.production_governor import verify_file_pillars  # noqa: E402
from DefFileGenerator.project_layout import ProjectLayout  # noqa: E402
from DefFileGenerator.versioning import (  # noqa: E402
    generate_catalog_readme,
    sync_versioning_for_range,
)
from DefFileGenerator.webdynsun_ini import (  # noqa: E402
    convert_sunpm_csv_to_webdynsun_ini,
    verify_webdynsun_ini,
)
from scripts.build_production_suite import write_production_machine_catalog  # noqa: E402


def _emit_range_definition(
    production_root: Path,
    manufacturer: str,
    range_name: str,
    prefix: str,
    category: str,
    model_label: str,
    rows: list[dict[str, Any]],
    notes_md: str,
    local_source_files: list[Path] | None = None,
) -> Path:
    """Write a strict 5-Pillar CSV, companion INI, sources/NOTES.md, and VERSIONS.json."""
    range_dir = production_root / manufacturer / range_name
    wpm_dir = range_dir / "WebdynSunPM"
    ini_dir = range_dir / "WebdynSun"
    src_dir = range_dir / "sources"
    wpm_dir.mkdir(parents=True, exist_ok=True)
    ini_dir.mkdir(parents=True, exist_ok=True)
    src_dir.mkdir(parents=True, exist_ok=True)

    stem = f"{prefix}_{manufacturer}_{range_name}_Generic"
    csv_path = wpm_dir / f"{stem}.csv"
    ini_path = ini_dir / f"{stem}.ini"

    seen_tags: set[str] = set()
    lines: list[list[str]] = [
        ["Modbus", category, manufacturer, model_label, "", "", "", "", "", "", ""]
    ]
    for idx, reg in enumerate(rows, start=1):
        tag = str(reg.get("Tag", "")).strip()
        if tag:
            if tag in seen_tags:
                tag = ""
            else:
                seen_tags.add(tag)
        lines.append(
            [
                str(idx),
                str(reg["Info1"]),
                str(reg["Info2"]),
                str(reg["Info3"]),
                "",
                Generator.sanitize_csv_field(str(reg["Name"])),
                tag,
                f"{float(reg.get('CoefA', 1.0)):.6f}",
                f"{float(reg.get('CoefB', 0.0)):.6f}",
                Generator.sanitize_csv_field(str(reg.get("Unit", ""))),
                str(reg.get("Action", "4")),
            ]
        )

    with staged_text_output(str(csv_path), encoding="utf-8") as fp:
        writer = csv.writer(fp, delimiter=";", lineterminator="\r\n")
        writer.writerows(lines)

    ok_csv, issues_csv = verify_file_pillars(csv_path, check_filename=True, strict_crlf=True)
    if not ok_csv:
        raise ValueError(f"5-Pillar validation failed for {csv_path}: {issues_csv}")

    gen = Generator()
    report = gen.validate_csv_detailed(str(csv_path), strict=True, strict_overlap=True)
    if not report.is_valid:
        raise ValueError(f"Schema/overlap validation failed for {csv_path}: {report.issues}")

    ok_conv, _diags = convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path)
    ok_ini, issues_ini = verify_webdynsun_ini(ini_path)
    if not ok_conv or not ok_ini:
        raise ValueError(f"INI validation failed for {ini_path}: {issues_ini}")

    for src_doc in local_source_files or []:
        if src_doc.is_file():
            dst = src_dir / src_doc.name
            if not dst.exists() or dst.stat().st_size != src_doc.stat().st_size:
                shutil.copyfile(str(src_doc), str(dst))

    with staged_text_output(str(src_dir / "NOTES.md"), encoding="utf-8") as fp:
        fp.write(notes_md.strip() + "\n")

    sync_versioning_for_range(range_dir, update_readme=True)
    return csv_path


def build_smappee_infinity(layout: ProjectLayout) -> Path:
    """Extract Smappee Infinity Modbus RTU meter map from the archived official XLSX."""
    xlsx = (
        layout.sources
        / "SMA"
        / "Meter"
        / "Smappee"
        / "Smappee Infinity Modbus energy meter registers.xlsx"
    )
    wb = openpyxl.load_workbook(str(xlsx), data_only=True)

    type_map = {
        "float": "F32_W",  # Official Encoding sheet: low word first, high word second
        "int32": "I32_W",
        "int16": "I16",
        "uint16": "U16",
    }
    unit_map = {
        "volt": "V",
        "ampere": "A",
        "watt": "W",
        "watthour": "Wh",
        "hertz": "Hz",
        "seconds": "s",
        "var": "var",
        "va": "VA",
        "%": "%",
        "°": "deg",
    }

    rows: list[dict[str, Any]] = []
    seen_addrs: set[int] = set()

    def _add_sheet(
        sheet_name: str,
        *,
        has_qualifier_col: bool = True,
        max_channel: int | None = None,
    ) -> None:
        ws = wb[sheet_name]
        for raw in list(ws.iter_rows(values_only=True))[1:]:
            if not raw or raw[0] is None:
                continue
            try:
                addr = int(raw[0])
            except (TypeError, ValueError):
                continue
            if addr in seen_addrs or addr < 0 or addr > 65535:
                continue
            raw_type = str(raw[3] or "").strip().lower()
            dtype = type_map.get(raw_type)
            if not dtype:
                continue
            if has_qualifier_col:
                qual = raw[4]
                if (
                    max_channel is not None
                    and isinstance(qual, (int, float))
                    and qual > max_channel
                ):
                    continue
                unit_raw = str(raw[5] or "").strip()
                rw_raw = str(raw[6] or "R").strip().upper()
                desc = str(raw[7] or "").strip()
                qual_label = f" [{qual}]" if qual is not None and str(qual).strip() != "" else ""
            else:
                qual = None
                unit_raw = str(raw[4] or "").strip()
                rw_raw = str(raw[5] or "R").strip().upper()
                desc = str(raw[6] or "").strip()
                qual_label = ""
            if not desc:
                continue
            unit = unit_map.get(unit_raw.lower(), unit_raw)
            name = f"{sheet_name}{qual_label} - {desc}"
            tag = ""
            if (
                sheet_name == "Voltages"
                and "fundamental" not in desc.lower()
                and "harmonic" not in desc.lower()
            ):
                phase_tag = {
                    "L1-N": "U_AC_1",
                    "L2-N": "U_AC_2",
                    "L3-N": "U_AC_3",
                    "L1-L2": "U_AC_L1L2",
                    "L2-L3": "U_AC_L2L3",
                    "L3-L1": "U_AC_L3L1",
                }
                tag = phase_tag.get(str(qual), "")
            elif sheet_name == "Currents" and "fundamental" not in desc.lower():
                curr_tag = {0: "I_AC_1", 1: "I_AC_2", 2: "I_AC_3"}
                if isinstance(qual, int):
                    tag = curr_tag.get(qual, "")
            elif sheet_name == "Powers" and qual == 0:
                dl = desc.lower()
                if dl.startswith("total active power"):
                    tag = "P_AC"
                elif dl.startswith("total reactive power"):
                    tag = "Q_AC"
                elif dl.startswith("total apparent power"):
                    tag = "S_AC"
                elif "power factor" in dl:
                    tag = "PF"
            elif sheet_name == "Energy" and qual == 0:
                dl = desc.lower()
                if "import" in dl:
                    tag = "E_IMP"
                elif "export" in dl:
                    tag = "E_EXP"
            elif sheet_name == "Frequency" and "actual frequency" in desc.lower():
                tag = "FREQ"
            elif sheet_name == "Bus Info" and qual == 0:
                if "serialnumber" in desc.lower():
                    tag = "SERIAL"
                elif "status word" in desc.lower():
                    tag = "STATE"

            action = "1" if rw_raw == "W" else "4"
            if "status" in desc.lower() or "error" in desc.lower():
                action = "9"
            seen_addrs.add(addr)
            rows.append(
                {
                    "Info1": "3",
                    "Info2": str(addr),
                    "Info3": dtype,
                    "Name": name,
                    "Tag": tag,
                    "CoefA": 1.0,
                    "CoefB": 0.0,
                    "Unit": unit,
                    "Action": action,
                }
            )

    _add_sheet("Voltages", has_qualifier_col=True)
    _add_sheet("Currents", has_qualifier_col=True, max_channel=11)
    _add_sheet("Powers", has_qualifier_col=True, max_channel=11)
    _add_sheet("Energy", has_qualifier_col=True, max_channel=11)
    _add_sheet("Frequency", has_qualifier_col=False)
    _add_sheet("Bus Info", has_qualifier_col=True, max_channel=0)

    rows.sort(key=lambda r: int(r["Info2"]))
    notes = """# Provenance & Wiring Notes — Smappee Infinity Modbus Energy Meter

- **Primary Official Source**: `Smappee Infinity Modbus energy meter registers.xlsx` (Smappee, 2019-09-04, archived in `sources/SMA/Meter/Smappee/`).
- **Physical Interface**: 2-wire RS-485 half-duplex, max 1,000 m, `1/8` unit load (up to 256 transceivers), 3240 VAC galvanic isolation.
- **UART Parameters**: `38400` or `115200 bps` (auto-detect), `8N1`, default Slave Address `61` (`1..247`).
- **Word Order (CRITICAL)**: Per official sheet `Encoding`, 32-bit `Float` and `Int32` values store **low 16-bit word first, high 16-bit word second** (`F32_W` / `I32_W`). Function codes: `FC 03` Read Holding, `FC 16` Write Multiple.
"""
    return _emit_range_definition(
        layout.production,
        "Smappee",
        "Infinity",
        "MET",
        "Meter",
        "Infinity Generic",
        rows,
        notes,
        local_source_files=[xlsx],
    )


def build_fronius_smartmeter_ts(layout: ProjectLayout) -> Path:
    """Extract Fronius Smart Meter TS (SunSpec Float Model 21x) from archived official XLSX."""
    xlsx = (
        layout.sources / "Fronius" / "Meter" / "SmartMeter" / "Smart_Meter_Register_Map_Float.xlsx"
    )
    wb = openpyxl.load_workbook(str(xlsx), data_only=True)
    ws = wb["Complete Map"]

    sunspec_tags = {
        "Mn": "MANUFACTURER",
        "Md": "MODEL",
        "SN": "SERIAL",
        "A": "I_AC",
        "AphA": "I_AC_1",
        "AphB": "I_AC_2",
        "AphC": "I_AC_3",
        "PhV": "U_AC",
        "PhVphA": "U_AC_1",
        "PhVphB": "U_AC_2",
        "PhVphC": "U_AC_3",
        "PPVphAB": "U_AC_L1L2",
        "PPVphBC": "U_AC_L2L3",
        "PPVphCA": "U_AC_L3L1",
        "Hz": "FREQ",
        "W": "P_AC",
        "WphA": "P_AC_1",
        "WphB": "P_AC_2",
        "WphC": "P_AC_3",
        "VA": "S_AC",
        "VAphA": "S_AC_1",
        "VAphB": "S_AC_2",
        "VAphC": "S_AC_3",
        "VAR": "Q_AC",
        "VARphA": "Q_AC_1",
        "VARphB": "Q_AC_2",
        "VARphC": "Q_AC_3",
        "PF": "PF",
        "PFphA": "PF_1",
        "PFphB": "PF_2",
        "PFphC": "PF_3",
        "TotWhExp": "E_EXP",
        "TotWhImp": "E_IMP",
        "Evt": "ALARM_1",
    }

    rows: list[dict[str, Any]] = []
    for raw in ws.iter_rows(values_only=True):
        if not raw or not isinstance(raw[0], (int, float)):
            continue
        start = int(raw[0])
        size = int(raw[2] or 1)
        sym = str(raw[5] or "").strip()
        desc = str(raw[6] or sym).strip()
        raw_type = str(raw[7] or "").strip().lower()
        unit = str(raw[8] or "").strip()
        if unit == "PF":
            unit = ""

        addr_field = str(start)
        if raw_type == "string":
            dtype = "STRING"
            addr_field = f"{start}_{size * 2}"
        elif raw_type == "float32":
            dtype = "F32"
        elif raw_type in ("uint32", "bitfield32"):
            dtype = "U32"
        elif raw_type == "uint16":
            dtype = "U16"
        else:
            continue

        action = "9" if sym == "Evt" else "4"
        rows.append(
            {
                "Info1": "3",
                "Info2": addr_field,
                "Info3": dtype,
                "Name": f"{sym} - {desc}" if desc != sym else sym,
                "Tag": sunspec_tags.get(sym, ""),
                "CoefA": 1.0,
                "CoefB": 0.0,
                "Unit": unit,
                "Action": action,
            }
        )

    notes = """# Provenance & Wiring Notes — Fronius Smart Meter TS (SunSpec Float Model 21x)

- **Primary Official Source**: `Smart_Meter_Register_Map_Float.xlsx` (Fronius International, archived in `sources/Fronius/Meter/SmartMeter/`).
- **Protocol**: SunSpec Modbus TCP (`Port 502`, Meter Unit ID `240` behind Fronius Datamanager / GEN24 / Tauro) or Modbus RTU (`9600 bps, 8N1`).
- **Model Layout**: SunSpec Common Model `1` (`40001..40069`) + AC-Meter Float32 Model `21x` (`40070..40195`) + End Block (`40196..40197`), `FC 03`, IEEE 754 Big-Endian `F32`.
"""
    return _emit_range_definition(
        layout.production,
        "Fronius",
        "SmartMeter_TS",
        "MET",
        "Meter",
        "SmartMeter TS Generic",
        rows,
        notes,
        local_source_files=[xlsx],
    )


def build_eastron_sdm630_v2(layout: ProjectLayout) -> Path:
    """Build Eastron SDM630-Modbus V2 (FC 04, Big-Endian Float32) from official protocol spec."""
    # Exact 0-based PDU addresses (Modicon 30001 -> PDU 0) verified from Eastron SDM630-Modbus V2 Protocol
    specs: list[tuple[int, str, str, str]] = [
        (0, "Phase 1 Line to Neutral Voltage", "U_AC_1", "V"),
        (2, "Phase 2 Line to Neutral Voltage", "U_AC_2", "V"),
        (4, "Phase 3 Line to Neutral Voltage", "U_AC_3", "V"),
        (6, "Phase 1 Current", "I_AC_1", "A"),
        (8, "Phase 2 Current", "I_AC_2", "A"),
        (10, "Phase 3 Current", "I_AC_3", "A"),
        (12, "Phase 1 Active Power", "P_AC_1", "W"),
        (14, "Phase 2 Active Power", "P_AC_2", "W"),
        (16, "Phase 3 Active Power", "P_AC_3", "W"),
        (18, "Phase 1 Apparent Power", "S_AC_1", "VA"),
        (20, "Phase 2 Apparent Power", "S_AC_2", "VA"),
        (22, "Phase 3 Apparent Power", "S_AC_3", "VA"),
        (24, "Phase 1 Reactive Power", "Q_AC_1", "var"),
        (26, "Phase 2 Reactive Power", "Q_AC_2", "var"),
        (28, "Phase 3 Reactive Power", "Q_AC_3", "var"),
        (30, "Phase 1 Power Factor", "PF_1", ""),
        (32, "Phase 2 Power Factor", "PF_2", ""),
        (34, "Phase 3 Power Factor", "PF_3", ""),
        (42, "Average Line to Neutral Voltage", "U_AC", "V"),
        (46, "Average Line Current", "", "A"),
        (48, "Sum of Line Currents", "I_AC", "A"),
        (52, "Total System Active Power", "P_AC", "W"),
        (56, "Total System Apparent Power", "S_AC", "VA"),
        (60, "Total System Reactive Power", "Q_AC", "var"),
        (62, "Total System Power Factor", "PF", ""),
        (70, "Supply Frequency", "FREQ", "Hz"),
        (72, "Total Import Active Energy", "E_IMP", "kWh"),
        (74, "Total Export Active Energy", "E_EXP", "kWh"),
        (76, "Total Import Reactive Energy", "", "kvarh"),
        (78, "Total Export Reactive Energy", "", "kvarh"),
        (200, "Line 1 to Line 2 Voltage", "U_AC_L1L2", "V"),
        (202, "Line 2 to Line 3 Voltage", "U_AC_L2L3", "V"),
        (204, "Line 3 to Line 1 Voltage", "U_AC_L3L1", "V"),
        (206, "Average Line to Line Voltage", "", "V"),
        (224, "Neutral Current", "", "A"),
        (342, "Total Active Energy", "E_TOT", "kWh"),
        (344, "Total Reactive Energy", "", "kvarh"),
    ]
    rows = [
        {
            "Info1": "4",
            "Info2": str(addr),
            "Info3": "F32",
            "Name": name,
            "Tag": tag,
            "CoefA": 1.0,
            "CoefB": 0.0,
            "Unit": unit,
            "Action": "4",
        }
        for addr, name, tag, unit in specs
    ]
    notes = """# Provenance & Wiring Notes — Eastron SDM630-Modbus V2 / SDM630MCT

- **Official Reference**: *Eastron SDM630-Modbus V2 / SDM630MCT Smart Meter Modbus Protocol* (`https://www.eastroneurope.com`).
- **Physical Wiring**: RS-485 2-wire half-duplex (`Pin 14 = A+`, `Pin 13 = B-`, `Pin 12 = GND` on SDM630MCT; `B-/A+/G` on SDM630-Modbus DIN).
- **UART Parameters**: Factory default `9600 bps, 8N1, Slave ID 1` (configurable `2400..38400 bps`, front-panel setup password `1000`).
- **Protocol Rule**: All measurement registers are **Input Registers (`FC 04`)**, IEEE 754 `Float32` Big-Endian (`ABCD`), occupying 2 registers per value (always poll even register counts).
"""
    return _emit_range_definition(
        layout.production,
        "Eastron",
        "SDM630_Modbus_V2",
        "MET",
        "Meter",
        "SDM630 Modbus V2 Generic",
        rows,
        notes,
    )


def build_shelly_pro_3em(layout: ProjectLayout) -> Path:
    """Build Shelly Pro 3EM Modbus TCP definition from official Shelly Gen2+ API docs."""
    # Official Shelly API Docs (shelly-api-docs.shelly.cloud): EM (31000+) & EMData (31160+)
    # Word order explicitly documented as mixed-endian / word-swapped CDAB (U32_W / F32_W)
    specs: list[tuple[int, str, str, str, str]] = [
        (31000, "U32_W", "EM Last Update Timestamp", "", "s"),
        (31011, "F32_W", "Total AC Current (All Phases)", "I_AC", "A"),
        (31013, "F32_W", "Total Active Power", "P_AC", "W"),
        (31015, "F32_W", "Total Apparent Power", "S_AC", "VA"),
        (31020, "F32_W", "Phase A Voltage", "U_AC_1", "V"),
        (31022, "F32_W", "Phase A Current", "I_AC_1", "A"),
        (31024, "F32_W", "Phase A Active Power", "P_AC_1", "W"),
        (31026, "F32_W", "Phase A Apparent Power", "S_AC_1", "VA"),
        (31028, "F32_W", "Phase A Power Factor", "PF_1", ""),
        (31040, "F32_W", "Phase B Voltage", "U_AC_2", "V"),
        (31042, "F32_W", "Phase B Current", "I_AC_2", "A"),
        (31044, "F32_W", "Phase B Active Power", "P_AC_2", "W"),
        (31046, "F32_W", "Phase B Apparent Power", "S_AC_2", "VA"),
        (31048, "F32_W", "Phase B Power Factor", "PF_2", ""),
        (31060, "F32_W", "Phase C Voltage", "U_AC_3", "V"),
        (31062, "F32_W", "Phase C Current", "I_AC_3", "A"),
        (31064, "F32_W", "Phase C Active Power", "P_AC_3", "W"),
        (31066, "F32_W", "Phase C Apparent Power", "S_AC_3", "VA"),
        (31068, "F32_W", "Phase C Power Factor", "PF_3", ""),
        (31160, "U32_W", "EMData Last Update Timestamp", "", "s"),
        (31162, "F32_W", "Total Active Energy Imported (Perpetual)", "E_IMP", "Wh"),
        (31164, "F32_W", "Total Active Energy Returned (Perpetual)", "E_EXP", "Wh"),
        (31170, "F32_W", "Phase A Total Active Energy", "", "Wh"),
    ]
    rows = [
        {
            "Info1": "4",
            "Info2": str(addr),
            "Info3": dtype,
            "Name": name,
            "Tag": tag,
            "CoefA": 1.0,
            "CoefB": 0.0,
            "Unit": unit,
            "Action": "4",
        }
        for addr, dtype, name, tag, unit in specs
    ]
    notes = """# Provenance & Wiring Notes — Shelly Pro 3EM (Modbus TCP)

- **Official Reference**: *Shelly Gen2+ Technical Documentation — EM & EMData Modbus Components* (`https://shelly-api-docs.shelly.cloud`).
- **Network Interface**: Ethernet `RJ45` (or Wi-Fi) via WebdynSunPM `LAN1`, **Modbus TCP Port `502`**, Unit ID `1` (enable Modbus-TCP in Shelly web UI -> Settings -> Modbus).
- **Word Order (CRITICAL)**: Per Shelly official docs, 32-bit `float` and `uint32` values use **word-swapped CDAB** (`low word first`, encoded as `F32_W` / `U32_W`).
- **CT Safety**: Connect split-core CTs (`120 A` or `400 A`) to `IA/IB/IC` matching voltage references `VA/VB/VC` and `N`; verify K->L arrow orientation toward load.
"""
    return _emit_range_definition(
        layout.production,
        "Shelly",
        "Pro_3EM",
        "MET",
        "Meter",
        "Pro 3EM Generic",
        rows,
        notes,
    )


def build_keba_kecontact_p30(layout: ProjectLayout) -> Path:
    """Build KEBA KeContact P30 c/x-series EV charger definition from official Modbus TCP Guide."""
    specs: list[tuple[int, str, str, str, float, str, str]] = [
        # (addr, dtype, name, tag, coef_a, unit, action)
        (
            1000,
            "U32",
            "Charging State (0=Start,1=NotReady,2=Ready,3=Charging,4=Error,5=AuthReject)",
            "STATE",
            1.0,
            "",
            "9",
        ),
        (
            1004,
            "U32",
            "Cable State (0=NoCable,1=Station,3=Locked,5=EV,7=LockedEV)",
            "",
            1.0,
            "",
            "4",
        ),
        (1006, "U32", "EVSE Error Code", "FAULT_CODE", 1.0, "", "9"),
        (1008, "U32", "Charging Current Phase L1", "I_AC_1", 0.001, "A", "4"),
        (1010, "U32", "Charging Current Phase L2", "I_AC_2", 0.001, "A", "4"),
        (1012, "U32", "Charging Current Phase L3", "I_AC_3", 0.001, "A", "4"),
        (1014, "U32", "Serial Number", "SERIAL", 1.0, "", "4"),
        (1016, "U32", "Product Type and Features", "MODEL", 1.0, "", "4"),
        (1018, "U32", "Firmware Version", "", 1.0, "", "4"),
        (1020, "U32", "Active Power", "P_AC", 0.001, "W", "4"),
        (1036, "U32", "Total Energy Meter (0.1 Wh)", "E_TOT", 0.0001, "kWh", "4"),
        (1040, "U32", "Voltage Phase L1", "U_AC_1", 1.0, "V", "4"),
        (1042, "U32", "Voltage Phase L2", "U_AC_2", 1.0, "V", "4"),
        (1044, "U32", "Voltage Phase L3", "U_AC_3", 1.0, "V", "4"),
        (1046, "U32", "Power Factor (0.1 %)", "PF", 0.001, "", "4"),
        (1100, "U32", "Max Charging Current Limit", "", 0.001, "A", "4"),
        (1110, "U32", "Max Hardware Supported Current", "", 0.001, "A", "4"),
        (1500, "U32", "RFID Tag Authorization ID", "", 1.0, "", "4"),
        (1502, "U32", "Current Session Charged Energy (0.1 Wh)", "E_DAY", 0.0001, "kWh", "4"),
        (1600, "U32", "Failsafe Current Setting", "", 0.001, "A", "4"),
        (5004, "U16", "CMD Set Charging Current (6000..63000 mA)", "", 1.0, "mA", "1"),
        (5010, "U16", "CMD Set Session Energy Limit (10 Wh steps)", "", 10.0, "Wh", "1"),
        (5012, "U16", "CMD Unlock Charging Plug", "", 1.0, "", "1"),
        (
            5014,
            "U16",
            "CMD Enable / Disable Charging Station (0=Disable, 1=Enable)",
            "CMD_ON",
            1.0,
            "",
            "1",
        ),
        (5016, "U16", "CMD Set Failsafe Current (0 or 6000..63000 mA)", "", 1.0, "mA", "1"),
        (5018, "U16", "CMD Set Failsafe Timeout (10..600 s)", "", 1.0, "s", "1"),
        (5020, "U16", "CMD Set Failsafe Persist (0=Volatile, 1=Persistent)", "", 1.0, "", "1"),
    ]
    rows = [
        {
            "Info1": "3",
            "Info2": str(addr),
            "Info3": dtype,
            "Name": name,
            "Tag": tag,
            "CoefA": coef_a,
            "CoefB": 0.0,
            "Unit": unit,
            "Action": action,
        }
        for addr, dtype, name, tag, coef_a, unit, action in specs
    ]
    notes = """# Provenance & Wiring Notes — KEBA KeContact P30 (c-series / x-series EVSE)

- **Official Reference**: *KEBA KeContact P30 Modbus TCP Programmer's Guide* (`https://www.keba.com`).
- **Network Interface**: Ethernet `RJ45` on WebdynSunPM `LAN1` OT VLAN, **Modbus TCP Port `502`**, **Unit ID `255`**.
- **Hardware Commissioning Prerequisite**: Set internal DIP switch **`DSW1.3 = ON`** and reboot via service button `T1` to enable Modbus TCP (mutually exclusive with legacy UDP mode).
- **Polling Rule**: Keep polling interval `> 0.5 s` to avoid overloading the wallbox MCU. Writable control registers `5004..5020` use `FC 06` (`U16`).
"""
    return _emit_range_definition(
        layout.production,
        "KEBA",
        "KeContact_P30",
        "OTH",
        "Other",
        "KeContact P30 Generic",
        rows,
        notes,
    )


def build_sigenergy_sigenstor_plant(layout: ProjectLayout) -> Path:
    """Build Sigenergy SigenStor Plant/ESS (Slave ID 247) from official Sigenergy Modbus Protocol."""
    specs: list[tuple[str, int, str, str, str, float, str, str]] = [
        # (fc, addr, dtype, name, tag, coef_a, unit, action)
        ("4", 30000, "U32", "Plant System Epoch Time", "", 1.0, "s", "4"),
        ("4", 30002, "I16", "Plant System Time Zone", "", 1.0, "min", "4"),
        (
            "4",
            30003,
            "U16",
            "EMS Work Mode (0=MaxSelf,1=AI,2=TOU,5=FullFeedIn,7=RemoteEMS)",
            "",
            1.0,
            "",
            "4",
        ),
        ("4", 30005, "I32", "Grid Sensor Active Power (+Import/-Export)", "", 0.001, "kW", "4"),
        ("4", 30007, "I32", "Grid Sensor Reactive Power", "", 0.001, "kvar", "4"),
        ("4", 30009, "U16", "On/Off Grid Status (0=On-Grid, 1=Off-Grid Auto)", "", 1.0, "", "9"),
        ("4", 30014, "U16", "ESS Battery State of Charge (SOC)", "SOC", 0.1, "%", "4"),
        ("4", 30031, "I32", "Plant Total Active Power", "P_AC", 0.001, "kW", "4"),
        ("4", 30033, "I32", "Plant Total Reactive Power", "Q_AC", 0.001, "kvar", "4"),
        ("4", 30035, "I32", "Plant Photovoltaic (PV) Power", "P_DC", 0.001, "kW", "4"),
        ("4", 30037, "I32", "ESS Battery Power (+Charge/-Discharge)", "", 0.001, "kW", "4"),
        ("4", 30039, "U32", "Available Max Active Power", "P_RATED", 0.001, "kW", "4"),
        (
            "4",
            30051,
            "U16",
            "Plant Running State (0=Standby,1=Running,2=Fault,3=Shutdown)",
            "STATE",
            1.0,
            "",
            "9",
        ),
        ("4", 30052, "I32", "Grid Sensor Phase A Active Power", "P_AC_1", 0.001, "kW", "4"),
        ("4", 30054, "I32", "Grid Sensor Phase B Active Power", "P_AC_2", 0.001, "kW", "4"),
        ("4", 30083, "U32", "ESS Rated Energy Capacity", "", 0.01, "kWh", "4"),
        ("4", 30085, "U16", "ESS Charge Cut-Off SOC", "", 0.1, "%", "4"),
        ("4", 30087, "U16", "ESS Battery State of Health (SOH)", "SOH", 0.1, "%", "4"),
        ("3", 40000, "U16", "CMD Plant Start / Stop (0=Stop, 1=Start)", "CMD_ON", 1.0, "", "1"),
        ("3", 40029, "U16", "CMD Remote EMS Enable (0=Disable, 1=Enable)", "", 1.0, "", "1"),
        ("3", 40031, "U16", "CMD Remote EMS Control Mode", "", 1.0, "", "1"),
        ("3", 40032, "U32", "CMD ESS Max Charging Power Limit", "", 0.001, "kW", "1"),
        ("3", 40034, "U32", "CMD ESS Max Discharging Power Limit", "", 0.001, "kW", "1"),
        (
            "3",
            40036,
            "U32",
            "CMD PV Max Active Power Curtailment Limit",
            "CMD_P_AC_SET_ABS",
            0.001,
            "kW",
            "1",
        ),
    ]
    rows = [
        {
            "Info1": fc,
            "Info2": str(addr),
            "Info3": dtype,
            "Name": name,
            "Tag": tag,
            "CoefA": coef_a,
            "CoefB": 0.0,
            "Unit": unit,
            "Action": action,
        }
        for fc, addr, dtype, name, tag, coef_a, unit, action in specs
    ]
    notes = """# Provenance & Wiring Notes — Sigenergy SigenStor Plant / ESS (Slave ID 247)

- **Official Reference**: *Sigenergy Modbus Protocol EN V2.5–V2.9* (`https://www.sigenergy.com`).
- **Network Interface**: Ethernet `RJ45` on WebdynSunPM `LAN1` OT VLAN, **Modbus TCP Port `502`**, **Plant Slave ID `247`** (enable Modbus TCP Server in Sigen app -> Settings -> System Settings -> Modbus TCP Server Settings).
- **Register Architecture**: Plant-level telemetry uses `FC 04` (`30000..30099`), Plant EMS dispatch commands use `FC 03 / FC 06 / FC 16` (`40000..40099`). Individual inverter telemetry resides at Slave ID `1..N` (`30500+`).
"""
    return _emit_range_definition(
        layout.production,
        "Sigenergy",
        "SigenStor_Plant_ESS",
        "BAT",
        "Battery",
        "SigenStor Plant ESS Generic",
        rows,
        notes,
    )


def main() -> int:
    layout = ProjectLayout(REPO_ROOT)
    builders = [
        build_smappee_infinity,
        build_fronius_smartmeter_ts,
        build_eastron_sdm630_v2,
        build_shelly_pro_3em,
        build_keba_kecontact_p30,
        build_sigenergy_sigenstor_plant,
    ]
    emitted: list[Path] = []
    for builder in builders:
        out = builder(layout)
        emitted.append(out)
        print(f"[CERTIFIED] {out.relative_to(REPO_ROOT).as_posix()}")

    generate_catalog_readme(
        layout.production,
        title="Webdyn Production Definitions Library (`production/`)",
        description="Certified library of industrial equipment Modbus definitions organized by `<Manufacturer>/<Range>/` with `WebdynSunPM/` (`.csv`), `WebdynSun/` (`.ini`), `sources/`, and `VERSIONS.json`.",
    )
    write_production_machine_catalog(layout.production)
    print(f"Generated and certified {len(emitted)} new official-source production ranges.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
