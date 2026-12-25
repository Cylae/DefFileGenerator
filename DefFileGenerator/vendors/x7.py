"""
Universal Generator for X7 All-In-One Commercial & Industrial BESS Definitions.
Strictly aligned with Apollo-Standard specifications:
- Sequential index 1..N
- Modbus protocol header (Modbus;)
- Exact 11 columns in header and all rows
- Decimal 0-based Modbus addressing and STRING length syntax (<addr>_<len>)
- Certified Webdyn action codes (0=Reserve, 1=Write/Command, 4=Telemetry/Read, 9=Status/Alarm)
- Canonical SunPM tags (unique single-tags per file)
- Strict UTF-8 encoding without BOM
- Standard naming pattern: <PREFIX>_<Manufacturer>_<Model>.csv
"""

from __future__ import annotations

import csv
import importlib.resources
import io
import json
import math
import tempfile
from contextlib import closing
from functools import lru_cache
from pathlib import Path
from types import MappingProxyType
from typing import Any

import openpyxl

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.extractor import _check_excel_archive, _read_excel_data
from DefFileGenerator.io_utils import atomic_copy_file, staged_text_output
from DefFileGenerator.production_governor import verify_file_pillars


def _freeze_json(value: Any) -> Any:
    if isinstance(value, dict):
        return MappingProxyType({k: _freeze_json(v) for k, v in value.items()})
    if isinstance(value, list):
        return tuple(_freeze_json(item) for item in value)
    return value


@lru_cache(maxsize=1)
def _load_x7_data() -> MappingProxyType[str, Any]:
    raw = (
        importlib.resources.files(__package__ or "DefFileGenerator.vendors")
        .joinpath("data/x7.json")
        .read_text(encoding="utf-8")
    )
    frozen: MappingProxyType[str, Any] = _freeze_json(json.loads(raw))
    return frozen


_X7_DATA = _load_x7_data()
UNIT_MAP: dict[str, str] = dict(_X7_DATA["unit_map"])


def normalize_unit(raw_unit: Any) -> str:
    """Normalizes engineering units."""
    if not raw_unit:
        return ""
    u_str = str(raw_unit).strip()
    return UNIT_MAP.get(u_str, u_str)


def normalize_datatype(raw_type: Any, is_string: bool = False) -> str:
    """Maps vendor type strings to canonical WebdynSunPM data types."""
    if is_string:
        return "STRING"
    if not raw_type:
        return "U16"
    t_str = str(raw_type).strip().upper()
    dtype_map: dict[str, str] = _load_x7_data()["datatype_map"]
    return dtype_map.get(t_str, "U16")


def compute_coefficients(scale: Any) -> tuple[float, float]:
    """
    Computes CoefA and CoefB from raw vendor scale.
    Formula: Engineering_Value = Raw_Value * CoefA + CoefB.
    """
    if scale is None:
        return 1.0, 0.0
    scale_str = str(scale).strip()
    scale_map: dict[str, float] = _load_x7_data()["scale_map"]
    if scale_str in scale_map:
        return float(scale_map[scale_str]), 0.0
    try:
        val = float(scale_str)
        if not math.isfinite(val) or val == 0.0:
            return 1.0, 0.0
        if val > 1.0:
            return 1.0 / val, 0.0
        return val, 0.0
    except ValueError:
        return 1.0, 0.0


def write_definition_file(
    output_path: Path,
    category: str,
    manufacturer: str,
    model: str,
    registers: list[dict[str, Any]],
) -> None:
    """
    Writes a strictly compliant WebdynSunPM CSV definition file in UTF-8 without BOM.
    Ensures sequential 1..N indexing, 11 columns, 6-decimal coefficients, and sanitized fields.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(dir=output_path.parent) as tmp_dir:
        staged_path = Path(tmp_dir) / output_path.name
        with staged_text_output(str(staged_path), encoding="utf-8") as fp:
            writer = csv.writer(fp, delimiter=";", lineterminator="\r\n")

            # Header: Modbus;<Category>;<Manufacturer>;<Model>;;;;;;;
            norm_proto = Generator.normalize_protocol("Modbus")
            writer.writerow(
                [
                    norm_proto,
                    Generator.sanitize_csv_field(category),
                    Generator.sanitize_csv_field(manufacturer),
                    Generator.sanitize_csv_field(model),
                    "",
                    "",
                    "",
                    "",
                    "",
                    "",
                    "",
                ]
            )

            # Data rows
            for idx, reg in enumerate(registers, start=1):
                fc = str(reg["fc"]).strip()
                addr = str(reg["address"]).strip()
                dtype = str(reg["data_type"]).strip()
                name = Generator.sanitize_csv_field(str(reg["name"]).strip())
                tag = Generator.sanitize_csv_field(str(reg.get("tag", "")).strip())
                coef_a = f"{float(reg.get('coef_a', 1.0)):.6f}"
                coef_b = f"{float(reg.get('coef_b', 0.0)):.6f}"
                unit = Generator.sanitize_unit(normalize_unit(reg.get("unit", "")))
                action = str(reg.get("action", "4")).strip()

                writer.writerow(
                    [
                        str(idx),
                        fc,
                        addr,
                        dtype,
                        "",
                        name,
                        tag,
                        coef_a,
                        coef_b,
                        unit,
                        action,
                    ]
                )

        # Validate against 5 Apollo Pillars before replacing output_path
        is_valid, issues = verify_file_pillars(staged_path)
        if not is_valid:
            raise ValueError(
                f"Validation failed for generated file {output_path.name}:\n" + "\n".join(issues)
            )
        atomic_copy_file(staged_path, output_path)


def parse_x7_workbook(xlsx_path: Path | str) -> dict[str, list[dict[str, Any]]]:
    """
    Parses all register sheets of the X7 Modbus TCP workbook into structured register lists.
    Returns a dict mapping subsystem name to its list of registers.
    """
    xlsx_path = Path(xlsx_path)
    if not xlsx_path.is_file():
        raise FileNotFoundError(f"X7 workbook not found at: {xlsx_path}")

    raw_bytes = _read_excel_data(str(xlsx_path))
    _check_excel_archive(raw_bytes)
    with closing(openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)) as wb:
        return _parse_x7_workbook_sheets(wb)


def _parse_x7_workbook_sheets(wb: openpyxl.Workbook) -> dict[str, list[dict[str, Any]]]:
    """Extract X7 register definitions from an open openpyxl workbook."""
    x7_data = _load_x7_data()
    ems_telemetry_tags: dict[str, list[str]] = x7_data["ems_telemetry_tags"]
    ems_signaling_tags: dict[str, list[str]] = x7_data["ems_signaling_tags"]
    ems_control_tags: dict[str, str] = x7_data["ems_control_tags"]
    ems_adjustment_tags: dict[str, str] = x7_data["ems_adjustment_tags"]
    bms_telemetry_tags: dict[str, list[str]] = x7_data["bms_telemetry_tags"]
    other_telemetry_string_addrs = set(x7_data["other_telemetry_string_addrs"])
    meter1_tags: dict[str, str] = x7_data["meter1_tags"]
    cabinet_aux_tags: dict[str, str] = x7_data["cabinet_aux_tags"]
    pcs_tags: dict[str, str] = x7_data["pcs_tags"]
    pcs_unit_overrides: dict[str, str] = x7_data["pcs_unit_overrides"]
    pcs_alarm_keywords: list[str] = x7_data["pcs_alarm_keywords"]
    other_signaling_tags: dict[str, str] = x7_data["other_signaling_tags"]

    # Structure to hold parsed registers per subsystem
    parsed: dict[str, list[dict[str, Any]]] = {
        "ems": [],
        "bms_summary": [],
        "bms_cells": [],
        "meters": [],
        "pcs": [],
        "cabinet": [],
        "all_in_one": [],
    }

    # 1. EMS-Telemetry (FC 4)
    ws = wb["EMS-Telemetry"]
    for r in list(ws.iter_rows(values_only=True))[2:]:
        if not any(r) or len(r) < 5 or r[3] is None:
            continue
        addr = r[3]
        if str(addr).lower() == "address":
            continue
        name = str(r[4]).strip()
        raw_type = r[6]
        raw_scale = r[8]
        raw_unit = r[9]
        remark = str(r[11]) if len(r) > 11 and r[11] else ""

        is_string = "24 bit" in remark.lower() or "string" in name.lower() or raw_type is None
        dtype = normalize_datatype(raw_type, is_string=is_string)
        coef_a, coef_b = compute_coefficients(raw_scale)
        addr_str = f"{addr}_24" if dtype == "STRING" else str(addr)

        # Determine tag & action
        action = "4"
        tag = ""
        mapped = ems_telemetry_tags.get(str(addr))
        if mapped is not None:
            tag, action = mapped[0], mapped[1]
        elif isinstance(addr, int) and 40000 <= addr <= 40018:
            f_idx = (addr - 40000) // 2 + 1
            tag = f"FAULT_CODE_{f_idx}"
            action = "9"

        reg_entry = {
            "fc": "4",
            "address": addr_str,
            "data_type": dtype,
            "name": f"EMS - {name}",
            "tag": tag,
            "coef_a": coef_a,
            "coef_b": coef_b,
            "unit": raw_unit,
            "action": action,
        }
        parsed["ems"].append(reg_entry)

    # 2. EMS-Remote Signaling (FC 3)
    ws = wb["EMS-Remote Signaling"]
    for r in list(ws.iter_rows(values_only=True))[2:]:
        if not any(r) or len(r) < 5 or r[3] is None:
            continue
        addr = r[3]
        if str(addr).lower() == "address":
            continue
        name = str(r[4]).strip()
        raw_type = r[6]
        raw_scale = r[8]
        raw_unit = r[9]
        coef_a, coef_b = compute_coefficients(raw_scale)
        dtype = normalize_datatype(raw_type)

        tag = ""
        action = "1"
        mapped_sig = ems_signaling_tags.get(str(addr))
        if mapped_sig is not None:
            tag, action = mapped_sig[0], mapped_sig[1]

        reg_entry = {
            "fc": "3",
            "address": str(addr),
            "data_type": dtype,
            "name": f"EMS - {name}",
            "tag": tag,
            "coef_a": coef_a,
            "coef_b": coef_b,
            "unit": raw_unit,
            "action": action,
        }
        parsed["ems"].append(reg_entry)

    # 3. EMS-Remote Control (FC 3)
    ws = wb["EMS-Remote Control"]
    for r in list(ws.iter_rows(values_only=True))[2:]:
        if not any(r) or len(r) < 5 or r[3] is None:
            continue
        addr = r[3]
        if str(addr).lower() == "address":
            continue
        name = str(r[4]).strip()
        raw_type = r[6]
        raw_scale = r[8]
        raw_unit = r[9]
        coef_a, coef_b = compute_coefficients(raw_scale)
        dtype = normalize_datatype(raw_type)

        tag = ems_control_tags.get(str(addr), "")
        if not tag and isinstance(addr, int) and 3000 <= addr <= 3437:
            # Mode scheduler slot
            slot = (addr - 3000) // 60 + 1
            offset = (addr - 3000) % 60
            tag = f"SCHED_{slot}_OFF_{offset}"

        reg_entry = {
            "fc": "3",
            "address": str(addr),
            "data_type": dtype,
            "name": f"EMS Control - {name}",
            "tag": tag,
            "coef_a": coef_a,
            "coef_b": coef_b,
            "unit": raw_unit,
            "action": "1",
        }
        parsed["ems"].append(reg_entry)

    # 4. EMS-Remote Adjustment (FC 3)
    ws = wb["EMS-Remote Adjustment"]
    for r in list(ws.iter_rows(values_only=True))[2:]:
        if not any(r) or len(r) < 5 or r[3] is None:
            continue
        addr = r[3]
        if str(addr).lower() == "address":
            continue
        name = str(r[4]).strip()
        # Discard deprecated duplicate 106
        if addr == 106 and name == "Total Reactive Power Command":
            continue
        raw_type = r[6]
        raw_scale = r[8]
        raw_unit = r[9]
        remark = str(r[11]) if len(r) > 11 and r[11] else ""

        is_string = "24 bit" in remark.lower() or raw_type is None
        dtype = normalize_datatype(raw_type, is_string=is_string)
        coef_a, coef_b = compute_coefficients(raw_scale)
        addr_str = f"{addr}_24" if dtype == "STRING" else str(addr)

        tag = ems_adjustment_tags.get(str(addr), "")

        reg_entry = {
            "fc": "3",
            "address": addr_str,
            "data_type": dtype,
            "name": f"EMS Adjust - {name}",
            "tag": tag,
            "coef_a": coef_a,
            "coef_b": coef_b,
            "unit": raw_unit,
            "action": "1",
        }
        parsed["ems"].append(reg_entry)

    # 5. BMS-Telemetry (FC 4)
    ws = wb["BMS-Telemetry"]
    for r in list(ws.iter_rows(values_only=True))[2:]:
        if not any(r) or len(r) < 5 or r[3] is None:
            continue
        addr = r[3]
        if str(addr).lower() == "address":
            continue
        name = str(r[4]).strip()
        raw_type = r[6]
        raw_scale = r[8]
        raw_unit = r[9]

        # Handle Cell Temperature block (128 registers)
        if str(addr) == "6200～6327":
            dtype = "I16"
            coef_a, coef_b = compute_coefficients(raw_scale or 1)
            for c_idx in range(128):
                cell_no = c_idx + 1
                pack_no = (c_idx // 32) + 1
                pack_cell = (c_idx % 32) + 1
                parsed["bms_cells"].append(
                    {
                        "fc": "4",
                        "address": str(6200 + c_idx),
                        "data_type": dtype,
                        "name": f"BMS Cell Temperature {cell_no} (Pack {pack_no} Sensor {pack_cell})",
                        "tag": f"T_CELL_{cell_no}",
                        "coef_a": coef_a,
                        "coef_b": coef_b,
                        "unit": "°C",
                        "action": "4",
                    }
                )
            continue

        # Handle Cell Voltage block (240 registers)
        if str(addr) == "6600～6839":
            dtype = "U16"
            coef_a, coef_b = compute_coefficients(raw_scale or 1000)
            for c_idx in range(240):
                cell_no = c_idx + 1
                pack_no = (c_idx // 60) + 1
                pack_cell = (c_idx % 60) + 1
                parsed["bms_cells"].append(
                    {
                        "fc": "4",
                        "address": str(6600 + c_idx),
                        "data_type": dtype,
                        "name": f"BMS Cell Voltage {cell_no} (Pack {pack_no} Cell {pack_cell})",
                        "tag": f"U_CELL_{cell_no}",
                        "coef_a": coef_a,
                        "coef_b": coef_b,
                        "unit": "V",
                        "action": "4",
                    }
                )
            continue

        if not isinstance(addr, int):
            continue

        dtype = normalize_datatype(raw_type)
        coef_a, coef_b = compute_coefficients(raw_scale)
        action = "4"
        tag = ""
        mapped_bms = bms_telemetry_tags.get(str(addr))
        if mapped_bms is not None:
            tag, action = mapped_bms[0], mapped_bms[1]

        reg_entry = {
            "fc": "4",
            "address": str(addr),
            "data_type": dtype,
            "name": f"BMS - {name}",
            "tag": tag,
            "coef_a": coef_a,
            "coef_b": coef_b,
            "unit": raw_unit,
            "action": action,
        }
        parsed["bms_summary"].append(reg_entry)

    # 6. BMS-Remote Control (FC 4)
    ws = wb["BMS-Remote Control"]
    for r in list(ws.iter_rows(values_only=True))[2:]:
        if not any(r) or len(r) < 5 or r[3] is None:
            continue
        addr = r[3]
        if str(addr).lower() == "address" or not isinstance(addr, int):
            continue
        name = str(r[4]).strip()
        raw_type = r[6]
        raw_scale = r[8]
        raw_unit = r[9]
        dtype = normalize_datatype(raw_type)
        coef_a, coef_b = compute_coefficients(raw_scale)

        tag = "P_CHG_MAX_ALLOWED" if addr == 2203 else "P_DISCHG_MAX_ALLOWED"
        reg_entry = {
            "fc": "4",
            "address": str(addr),
            "data_type": dtype,
            "name": f"BMS - {name}",
            "tag": tag,
            "coef_a": coef_a,
            "coef_b": coef_b,
            "unit": raw_unit,
            "action": "4",
        }
        parsed["bms_summary"].append(reg_entry)

    # 7. BMS-Remote Signaling (FC 2)
    ws = wb["BMS-Remote Signaling"]
    for r in list(ws.iter_rows(values_only=True))[2:]:
        if not any(r) or len(r) < 5 or r[3] is None:
            continue
        addr = r[3]
        if str(addr).lower() == "address" or not isinstance(addr, int):
            continue
        name = str(r[4]).strip()
        reg_entry = {
            "fc": "2",
            "address": str(addr),
            "data_type": "U16",
            "name": f"BMS Alarm - {name}",
            "tag": "ALARM_BMS_COMM_FAULT",
            "coef_a": 1.0,
            "coef_b": 0.0,
            "unit": "",
            "action": "9",
        }
        parsed["bms_summary"].append(reg_entry)

    # 8. Other Devices-Telemetry (FC 4)
    ws = wb["Other Devices-Telemetry"]
    for r in list(ws.iter_rows(values_only=True))[2:]:
        if not any(r) or len(r) < 5 or r[3] is None:
            continue
        addr = r[3]
        if str(addr).lower() == "address" or not isinstance(addr, int):
            continue
        name = str(r[4]).strip()
        raw_type = r[6]
        raw_scale = r[8]
        raw_unit = r[9]
        remark = str(r[11]) if len(r) > 11 and r[11] else ""

        is_string = (
            "24 bit" in remark.lower() or raw_type is None and addr in other_telemetry_string_addrs
        )
        dtype = normalize_datatype(raw_type, is_string=is_string)
        coef_a, coef_b = compute_coefficients(raw_scale)
        addr_str = f"{addr}_24" if dtype == "STRING" else str(addr)

        # Classify by device subsystem
        if 55100 <= addr <= 55121:
            # Meter 1 (Power Grid)
            tag = meter1_tags.get(str(addr), "")

            parsed["meters"].append(
                {
                    "fc": "4",
                    "address": addr_str,
                    "data_type": dtype,
                    "name": f"Meter 1 Grid - {name}",
                    "tag": tag,
                    "coef_a": coef_a,
                    "coef_b": coef_b,
                    "unit": raw_unit,
                    "action": "4",
                }
            )

        elif 55150 <= addr <= 55171:
            # Meter 2 (Third-Party PV)
            off = addr - 55150
            parsed["meters"].append(
                {
                    "fc": "4",
                    "address": addr_str,
                    "data_type": dtype,
                    "name": f"Meter 2 PV - {name}",
                    "tag": f"MET2_PV_PARAM_{off}",
                    "coef_a": coef_a,
                    "coef_b": coef_b,
                    "unit": raw_unit,
                    "action": "4",
                }
            )

        elif 55200 <= addr <= 55221:
            # Meter 3 (Diesel Generator)
            off = addr - 55200
            parsed["meters"].append(
                {
                    "fc": "4",
                    "address": addr_str,
                    "data_type": dtype,
                    "name": f"Meter 3 Gen - {name}",
                    "tag": f"MET3_GEN_PARAM_{off}",
                    "coef_a": coef_a,
                    "coef_b": coef_b,
                    "unit": raw_unit,
                    "action": "4",
                }
            )

        elif 60100 <= addr <= 60105 or 60110 <= addr <= 60111:
            # Cabinet Auxiliaries (Liquid Cooler / Dehumidifier Telemetry)
            tag = cabinet_aux_tags.get(str(addr), "")
            parsed["cabinet"].append(
                {
                    "fc": "4",
                    "address": addr_str,
                    "data_type": dtype,
                    "name": f"Cabinet Aux - {name}",
                    "tag": tag,
                    "coef_a": coef_a,
                    "coef_b": coef_b,
                    "unit": raw_unit,
                    "action": "4",
                }
            )

        else:
            # PCS Inverter Data, Energies, and Parameters
            tag = pcs_tags.get(str(addr), "")
            if str(addr) in pcs_unit_overrides:
                raw_unit = pcs_unit_overrides[str(addr)]
            if not tag and 55800 <= addr <= 55847:
                offset = addr - 55800
                pv_no = (offset // 3) + 1
                prefix = ("U_DC_PV", "I_DC_PV", "P_DC_PV")[offset % 3]
                tag = f"{prefix}{pv_no}"

            pcs_action = "4"
            if any(kw in name.lower() for kw in pcs_alarm_keywords):
                pcs_action = "9"

            parsed["pcs"].append(
                {
                    "fc": "4",
                    "address": addr_str,
                    "data_type": dtype,
                    "name": f"PCS - {name}",
                    "tag": tag,
                    "coef_a": coef_a,
                    "coef_b": coef_b,
                    "unit": raw_unit,
                    "action": pcs_action,
                }
            )

    # 9. Other Devices-Remote Signaling (FC 2 and FC 4)
    ws = wb["Other Devices-Remote Signaling"]
    curr_fc = "2"
    for r in list(ws.iter_rows(values_only=True)):
        if not any(r):
            continue
        r0 = str(r[0]).strip() if r[0] is not None else ""
        if "0x04" in r0:
            curr_fc = "4"
            continue
        if "0x02" in r0:
            curr_fc = "2"
            continue
        if r0.lower() == "device type" or (len(r) > 3 and str(r[3]).lower() == "address"):
            continue

        if len(r) > 3 and isinstance(r[3], int):
            addr = r[3]
            name = str(r[4]).strip() if len(r) > 4 and r[4] is not None else ""
            raw_type = r[6] if len(r) > 6 else None
            dtype = normalize_datatype(raw_type)

            tag = other_signaling_tags.get(str(addr), "")
            if not tag and 56100 <= addr <= 56125:
                off = addr - 56100
                tag = f"DIAG_PERIPHERAL_{off}"

            parsed["cabinet"].append(
                {
                    "fc": curr_fc,
                    "address": str(addr),
                    "data_type": dtype,
                    "name": f"Safety/Aux - {name}",
                    "tag": tag,
                    "coef_a": 1.0,
                    "coef_b": 0.0,
                    "unit": "",
                    "action": "9",
                }
            )

    # 10. Other Devices-Remote Adjustment (FC 3)
    ws = wb["Other Devices-Remote Adjustment"]
    for r in list(ws.iter_rows(values_only=True))[2:]:
        if not any(r) or len(r) < 5 or r[3] is None:
            continue
        addr = r[3]
        if str(addr).lower() == "address" or not isinstance(addr, int):
            continue
        name = str(r[4]).strip()
        raw_type = r[6]
        raw_scale = r[8]
        raw_unit = r[9]
        dtype = normalize_datatype(raw_type)
        coef_a, coef_b = compute_coefficients(raw_scale)

        tag = "CMD_DEHUM_SETPOINT" if addr == 60120 else "CMD_DEHUM_MARGIN"
        parsed["cabinet"].append(
            {
                "fc": "3",
                "address": str(addr),
                "data_type": dtype,
                "name": f"Cabinet Setting - {name}",
                "tag": tag,
                "coef_a": coef_a,
                "coef_b": coef_b,
                "unit": raw_unit,
                "action": "1",
            }
        )

    # Build Master All-In-One Definition
    # Combines: ems + bms_summary + meters + pcs + cabinet + bms_cells
    # Ensures tag uniqueness across the entire system
    seen_single_tags: set[str] = set()
    single_tag_whitelist = set(x7_data["single_tag_whitelist"])

    all_in_one_regs: list[dict[str, Any]] = []

    # Order: EMS -> BMS Summary -> Meters -> PCS -> Cabinet -> Cells
    combined_groups = [
        parsed["ems"],
        parsed["bms_summary"],
        parsed["meters"],
        parsed["pcs"],
        parsed["cabinet"],
        parsed["bms_cells"],
    ]

    for grp in combined_groups:
        for reg in grp:
            clean_reg = dict(reg)
            t = clean_reg.get("tag", "").strip()
            if t in single_tag_whitelist:
                if t in seen_single_tags:
                    # Differentiate duplicate single tags for master file
                    clean_reg["tag"] = f"{t}_SUB"
                else:
                    seen_single_tags.add(t)
            all_in_one_regs.append(clean_reg)

    parsed["all_in_one"] = all_in_one_regs
    return parsed


def generate_all_x7_definitions(
    source_wb_path: Path | str,
    output_dir: Path | str,
) -> dict[str, Path]:
    """
    Generates the complete certified X7 definition suite:
    1. BAT_X7_BESS-AllInOne.csv
    2. BAT_X7_EMS.csv
    3. BAT_X7_BMS.csv
    4. BAT_X7_BMS-Cells.csv
    5. MET_X7_Meters.csv
    6. INV_X7_PCS.csv
    7. OTH_X7_Cabinet.csv
    """
    source_path = Path(source_wb_path)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    parsed = parse_x7_workbook(source_path)

    generated_files: dict[str, Path] = {}

    for fname, cat, mfg, model, parsed_key in _load_x7_data()["targets"]:
        target_path = out_dir / fname
        write_definition_file(target_path, cat, mfg, model, parsed[parsed_key])
        generated_files[fname] = target_path

    return generated_files


def deploy_redundant_definitions(
    generated_files: dict[str, Path],
    workspace_dir: Path | str,
) -> None:
    """
    Deploys generated files across all synchronized production & definition directories:
    - production/
    - Definitions/X7/
    - Definitions/
    - X7_Definitions/
    - generated_definitions/
    - tagged_definitions/
    """
    ws = Path(workspace_dir)
    target_dirs = [ws.joinpath(*parts) for parts in _load_x7_data()["redundant_target_subdirs"]]

    for d in target_dirs:
        d.mkdir(parents=True, exist_ok=True)
        for fname, src_file in generated_files.items():
            dest = d / fname
            if src_file.resolve() == dest.resolve():
                continue
            atomic_copy_file(src_file, dest)
