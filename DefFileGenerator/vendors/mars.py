#!/usr/bin/env python3
"""
Dedicated Mars Renewable Definition Generator
Strictly adheres to WebdynSunPM standard specification and user instructions:
- MarsRenewable_LocalControler.csv (ID 247: LC Overview FC4 + EMS Writes FC3)
- MarsRenewable_PCS-Bank-Rack.csv (Device ID 1: FC2 Alarms + DIO1 + PCS1 + Bank1)
- MarsRenewable_Rack-Cell.csv (Device ID 2: Rack 1 + Cell 1..N)
- MarsRenewable_LC-AC.csv (Device ID 1: Liquid Cooling 1 + Air Conditioning 1)
- MarsRenewable_Meter.csv (Device ID 1: Bidirectional Meter 1)
- MarsRenewable_PV.csv (Device ID 1: PV Inverter 1)
"""

import argparse
import csv
import hashlib
import io
import json
import math
import re
import sys
from contextlib import closing
from pathlib import Path
from typing import Any

if __name__ == "__main__":
    _repo_root = Path(__file__).resolve().parents[2]
    if str(_repo_root) not in sys.path:
        sys.path.insert(0, str(_repo_root))

try:
    import openpyxl  # noqa: E402
except ModuleNotFoundError as exc:
    raise ModuleNotFoundError(
        "No module named 'openpyxl'. Please run this script with the virtual environment "
        "(e.g. .venv\\Scripts\\python.exe) or install openpyxl via 'pip install openpyxl'."
    ) from exc

from DefFileGenerator.def_gen import Generator  # noqa: E402
from DefFileGenerator.extractor import _check_excel_archive, _read_excel_data  # noqa: E402
from DefFileGenerator.io_utils import staged_text_output  # noqa: E402
from DefFileGenerator.knowledge_miner import is_canonical_sunpm_tag  # noqa: E402
from DefFileGenerator.production_governor import verify_file_pillars  # noqa: E402
from DefFileGenerator.project_layout import PROJECT_LAYOUT  # noqa: E402
from DefFileGenerator.range_consolidator import _occupied_slots, is_legacy_range  # noqa: E402
from DefFileGenerator.versioning import sync_versioning_for_range  # noqa: E402
from DefFileGenerator.webdynsun_ini import (  # noqa: E402
    convert_sunpm_csv_to_webdynsun_ini,
    verify_webdynsun_ini,
)

CANONICAL_MARS_RANGES: tuple[str, ...] = (
    "LocalController_EMS",
    "LocalController_PCS_Bank",
    "LocalController_PV",
    "LocalController_Meter",
    "LocalController_LiquidCooling",
    "LocalController_AirCooling",
    "LocalController_Rack_Cell",
    "LocalController_Unit1",
)

_PCS_TAG_MAP: dict[int, str] = {
    2: "U_AC_L1L2",
    4: "U_AC_L2L3",
    6: "U_AC_L3L1",
    8: "I_AC_1",
    10: "I_AC_2",
    12: "I_AC_3",
    14: "FREQ",
    16: "P_AC",
    18: "Q_AC",
    20: "S_AC",
    22: "PF",
    24: "P_AC_1",
    26: "P_AC_2",
    28: "P_AC_3",
    30: "Q_AC_1",
    32: "Q_AC_2",
    34: "Q_AC_3",
    36: "S_AC_1",
    38: "S_AC_2",
    40: "S_AC_3",
    42: "PF_1",
    44: "PF_2",
    46: "PF_3",
    48: "TEMP_INT",
    50: "TEMP_AMB",
    54: "E_TOT",
    58: "E_DAY",
}

_BANK_TAG_MAP: dict[int, str] = {
    5000: "U_DC",
    5002: "I_DC",
    5004: "SOC",
    5006: "SOH",
    5008: "R_ISO",
}

_RACK_TAG_MAP: dict[int, str] = {
    1: "U_DC",
    3: "I_DC",
    5: "SOC",
    7: "SOH",
    9: "R_ISO",
    25: "TEMP_CELL",
}

_METER_TAG_MAP: dict[int, str] = {
    10000: "E_IMP",
    10010: "E_EXP",
    10020: "P_AC",
}

_PV_TAG_MAP: dict[int, str] = {
    25002: "U_AC_1",
    25004: "U_AC_2",
    25006: "U_AC_3",
    25008: "I_AC_1",
    25010: "I_AC_2",
    25012: "I_AC_3",
    25014: "FREQ",
    25016: "P_AC",
    25018: "Q_AC",
    25020: "S_AC",
    25022: "PF",
    25024: "P_AC_1",
    25026: "P_AC_2",
    25028: "P_AC_3",
    25030: "Q_AC_1",
    25032: "Q_AC_2",
    25034: "Q_AC_3",
    25036: "S_AC_1",
    25038: "S_AC_2",
    25040: "S_AC_3",
    25042: "PF_1",
    25044: "PF_2",
    25046: "PF_3",
    25048: "TEMP_INT",
    25050: "TEMP_AMB",
    25054: "E_TOT",
    25058: "E_DAY",
    25062: "P_DC_MPPT_1",
    25064: "U_DC_MPPT_1",
    25066: "I_DC_MPPT_1",
}


def _clean_mars_name(raw: Any) -> str:
    """Normalizes full-width punctuation, tabs, and whitespace in workbook labels."""
    if raw is None:
        return ""
    s = str(raw).replace("（", " (").replace("）", ")")
    s = s.replace("\t", " ").replace("\r", " ").replace("\n", " ")
    return re.sub(r"\s+", " ", s).strip()


def normalize_unit(unit_raw: Any) -> tuple[str, float]:
    """Normalizes engineering units and extracts scaling factors."""
    if not unit_raw:
        return "", 1.0
    u = str(unit_raw).strip()
    if u in ("-", "/", "1"):
        return "", 1.0
    if u.lower() == "0.01hz":
        return "Hz", 0.01
    if u.lower() in ("℃", "°c", "degc", "celsius", "degr.celsius"):
        return "°C", 1.0
    if u.lower() in ("ω", "ohm", "ohms"):
        return "Ω", 1.0
    if u.lower() == "kvar":
        return "kvar", 1.0
    if u.lower() == "var":
        return "Var", 1.0
    if u.lower() in ("pct", "%"):
        return "%", 1.0
    return u, 1.0


def normalize_type(type_raw: Any) -> str:
    """Maps vendor type strings to canonical WebdynSunPM data types."""
    if not type_raw:
        return "U16"
    t = str(type_raw).strip().lower()
    if "float" in t or t in ("f32", "float32"):
        return "F32"
    if t in ("u32", "uint32"):
        return "U32"
    if t in ("i32", "int32"):
        return "I32"
    if t in ("i16", "int16"):
        return "I16"
    if t in ("u16", "uint16", "bit", "bits", "bool", "boolean"):
        return "U16"
    return "U16"


def determine_action(name: str, fc: str, is_reserve: bool, default_action: str = "4") -> str:
    """Determines WebdynSunPM Action code based on signal role."""
    if is_reserve:
        return "0"
    if fc in ("1", "16", "3") and (
        "mode" in name.lower()
        or "duration" in name.lower()
        or ("power" in name.lower() and "set" in name.lower())
        or "working mode" in name.lower()
    ):
        return "1"
    name_lower = name.lower()
    if any(
        k in name_lower
        for k in ("alarm", "status", "fault", "crash-stop", "trip", "feedback", "indicator")
    ):
        return "9"
    return default_action


def write_definition_file(
    output_path: str | Path,
    protocol: str,
    category: str,
    manufacturer: str,
    model: str,
    registers: list[dict[str, Any]],
    strict_overlap: bool = True,
) -> tuple[bool, Any]:
    """Writes a strictly compliant WebdynSunPM definition file in UTF-8 without BOM."""
    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    norm_proto = Generator.normalize_protocol(protocol)
    with staged_text_output(str(out_path), encoding="utf-8") as f:
        writer = csv.writer(f, delimiter=";", lineterminator="\r\n")
        # 11 columns in header (10 semicolons)
        writer.writerow([norm_proto, category, manufacturer, model, "", "", "", "", "", "", ""])

        for idx, reg in enumerate(registers, start=1):
            writer.writerow(
                [
                    str(idx),
                    str(reg["Info1"]),
                    str(reg["Info2"]),
                    str(reg["Info3"]),
                    "",
                    Generator.sanitize_csv_field(str(reg["Name"])),
                    Generator.sanitize_csv_field(str(reg.get("Tag", ""))),
                    f"{float(reg['CoefA']):.6f}",
                    f"{float(reg['CoefB']):.6f}",
                    Generator.sanitize_csv_field(str(reg.get("Unit", ""))),
                    str(reg["Action"]),
                ]
            )

    gen = Generator()
    report = gen.validate_csv_detailed(str(out_path), strict=True, strict_overlap=strict_overlap)
    return report.is_valid, report


def parse_mars_workbook_all(xlsx_path: str | Path) -> dict[str, list[dict[str, Any]]]:
    """Parses all required sheets from the Mars Local Controller V7.0 workbook."""
    raw_bytes = _read_excel_data(str(xlsx_path))
    _check_excel_archive(raw_bytes)
    with closing(openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)) as wb:
        return _parse_mars_workbook_sheets(wb)


def _parse_mars_workbook_sheets(wb: openpyxl.Workbook) -> dict[str, list[dict[str, Any]]]:
    """Extract Mars register definitions from an open openpyxl workbook."""

    # 1. Sheet: LC Information
    ws_lc = wb["LC Information"]
    lc_rows = list(ws_lc.iter_rows(values_only=True))

    # Overview: FC 0x04, ID 247 (rows 6 to 10)
    lc_overview = []
    for r in lc_rows[5:10]:
        if r and r[0] is not None and str(r[0]).strip().isdigit():
            addr = int(str(r[0]).strip())
            name = f"LC Overview - {_clean_mars_name(r[2])}"
            dtype = normalize_type(r[4])
            lc_overview.append(
                {
                    "Info1": "4",
                    "Info2": str(addr),
                    "Info3": dtype,
                    "Name": name,
                    "Tag": "",
                    "CoefA": 1.0,
                    "CoefB": 0.0,
                    "Unit": "",
                    "Action": "4",
                }
            )

    # EMS Writes: FC 0x16 / FC 0x03, ID 247 (rows 18 to 24)
    lc_writes = []
    ems_tags = {
        0: "",
        1: "",
        3: "",
        4: "CMD_P_AC_SET_ABS",
        6: "",
        8: "",
        9: "",
    }
    for r in lc_rows[17:24]:
        if r and r[0] is not None and str(r[0]).strip().isdigit():
            addr = int(str(r[0]).strip())
            name = f"EMS - {_clean_mars_name(r[2])}"
            unit, factor = normalize_unit(r[3])
            dtype = normalize_type(r[4])
            # Reactive power is marked as not supported / empty point in notes
            action = "0" if addr == 6 else "1"
            tag = ems_tags.get(addr, "")
            lc_writes.append(
                {
                    "Info1": "3",
                    "Info2": str(addr),
                    "Info3": dtype,
                    "Name": name,
                    "Tag": tag,
                    "CoefA": 1.0 if dtype == "F32" else factor,
                    "CoefB": 0.0,
                    "Unit": unit,
                    "Action": action,
                }
            )

    # LC Alarms: FC 0x02, ID 1 (rows 30 to 33)
    lc_alarms = []
    for r in lc_rows[29:33]:
        if r and r[0] is not None and str(r[0]).strip().isdigit():
            addr = int(str(r[0]).strip())
            name = f"{_clean_mars_name(r[2])} [0=normal, 1=alarm]"
            lc_alarms.append(
                {
                    "Info1": "2",
                    "Info2": str(addr),
                    "Info3": "U16",
                    "Name": name,
                    "Tag": "",
                    "CoefA": 1.0,
                    "CoefB": 0.0,
                    "Unit": "",
                    "Action": "9",
                }
            )

    # Helper to parse single equipment template
    def parse_single_equipment(sheet_name: str, skip_header: int = 6) -> list[dict[str, Any]]:
        ws = wb[sheet_name]
        items = []
        rows = list(ws.iter_rows(values_only=True))
        for r in rows[skip_header:]:
            if not r or r[0] is None:
                continue

            # Check if any cell has '...' indicating equipment 1 section has ended
            row_str = " ".join(str(c) for c in r if c is not None)
            if "..." in row_str:
                break

            equip = str(r[1]).strip() if len(r) > 1 and r[1] else ""
            if equip and not equip.startswith("1#"):
                break

            addr_str = str(r[0]).strip()
            if not addr_str.isdigit():
                continue
            addr = int(addr_str)

            name = _clean_mars_name(r[2]) if len(r) > 2 and r[2] else ""
            unit_val = str(r[4]).strip() if len(r) > 4 and r[4] else ""
            type_val = str(r[5]).strip() if len(r) > 5 and r[5] else ""
            notes = _clean_mars_name(r[6]) if len(r) > 6 and r[6] else ""

            unit, unit_factor = normalize_unit(unit_val)
            dtype = normalize_type(type_val)

            # Fix verified V7.0 workbook unit typos on apparent power and AC humidity
            if (
                sheet_name in ("PCS Information", "PV Information")
                and "apparent power" in name.lower()
            ):
                unit = "kVA"
            if (
                sheet_name == "Air Conditioning Information"
                and not unit
                and any(k in name.lower() for k in ("dehumidification", "relative humidity"))
            ):
                unit = "%"

            # V7.0 sheet Rule #1: IEEE-754 floats carry direct engineering values (Accuracy col is display resolution only)
            coef_a = 1.0 if dtype == "F32" else unit_factor
            is_reserve = "reserve" in name.lower()
            action = determine_action(name, "4", is_reserve)

            # Fix known vendor overlap typo: Branch 2~n DC Current listed at 71 instead of 72
            if addr == 71 and "branch 2~n dc current" in name.lower():
                addr = 72

            items.append(
                {
                    "addr": addr,
                    "name": name,
                    "dtype": dtype,
                    "unit": unit,
                    "coef_a": coef_a,
                    "action": action,
                    "notes": notes,
                }
            )
        return items

    pcs_items = parse_single_equipment("PCS Information")
    bank_items = parse_single_equipment("Bank Information")
    meter_items = parse_single_equipment("Meter Information")
    ac_items = parse_single_equipment("Air Conditioning Information")
    dio_items = parse_single_equipment("DIO Information")
    pv_items = parse_single_equipment("PV Information")
    lc_cool_items = parse_single_equipment("Liquid Cooling Information")

    # Rack and Cell Information
    ws_rack = wb["Rack and Cell Information"]
    rack_rows = list(ws_rack.iter_rows(values_only=True))
    rack_items = []
    cell_items = []
    in_cell = False

    for r in rack_rows[6:]:
        if not r or r[0] is None:
            continue
        addr_str = str(r[0]).strip()
        if not addr_str.isdigit():
            if "..." in addr_str:
                in_cell = True
            continue
        addr = int(addr_str)
        name = _clean_mars_name(r[2]) if len(r) > 2 and r[2] else ""
        unit_val = str(r[4]).strip() if len(r) > 4 and r[4] else ""
        type_val = str(r[5]).strip() if len(r) > 5 and r[5] else ""
        unit, factor = normalize_unit(unit_val)
        dtype = normalize_type(type_val)
        action = "9" if "status" in name.lower() or "alarm" in name.lower() else "4"

        if addr < 100 and not in_cell:
            rack_items.append(
                {
                    "addr": addr,
                    "name": name,
                    "dtype": dtype,
                    "unit": unit,
                    "coef_a": 1.0 if dtype == "F32" else factor,
                    "action": action,
                }
            )
        elif 100 <= addr <= 109:
            cell_items.append(
                {
                    "addr": addr,
                    "name": name,
                    "dtype": dtype,
                    "unit": unit,
                    "coef_a": 1.0 if dtype == "F32" else factor,
                    "action": action,
                }
            )

    return {
        "lc_overview": lc_overview,
        "lc_writes": lc_writes,
        "lc_alarms": lc_alarms,
        "pcs": pcs_items,
        "bank": bank_items,
        "meter": meter_items,
        "ac": ac_items,
        "dio": dio_items,
        "pv": pv_items,
        "lc_cooling": lc_cool_items,
        "rack": rack_items,
        "cell": cell_items,
    }


def _assign_unique_tag(candidate: str, used_tags: set[str]) -> str:
    if not candidate or candidate in used_tags:
        return ""
    used_tags.add(candidate)
    return candidate


def _build_ems_regs(raw: dict[str, list[dict[str, Any]]]) -> list[dict[str, Any]]:
    return [dict(r) for r in raw["lc_overview"]] + [dict(r) for r in raw["lc_writes"]]


def _build_dio1_regs(raw: dict[str, list[dict[str, Any]]]) -> list[dict[str, Any]]:
    regs: list[dict[str, Any]] = []
    for item in raw["dio"]:
        if item["action"] != "0" and item["addr"] <= 20021:
            regs.append(
                {
                    "Info1": "4",
                    "Info2": str(item["addr"]),
                    "Info3": item["dtype"],
                    "Name": f"DIO1 {item['name']}",
                    "Tag": "",
                    "CoefA": item["coef_a"],
                    "CoefB": 0.0,
                    "Unit": item["unit"],
                    "Action": item["action"],
                }
            )
    return regs


def _build_pcs1_regs(
    raw: dict[str, list[dict[str, Any]]], used_tags: set[str] | None = None
) -> list[dict[str, Any]]:
    tags = used_tags if used_tags is not None else set()
    regs: list[dict[str, Any]] = []
    for item in raw["pcs"]:
        if item["action"] != "0":
            addr = item["addr"]
            if addr in (68, 70, 72) and "2~n" in item["name"]:
                continue
            regs.append(
                {
                    "Info1": "4",
                    "Info2": str(addr),
                    "Info3": item["dtype"],
                    "Name": f"PCS1 {item['name']}",
                    "Tag": _assign_unique_tag(_PCS_TAG_MAP.get(addr, ""), tags),
                    "CoefA": item["coef_a"],
                    "CoefB": 0.0,
                    "Unit": item["unit"],
                    "Action": item["action"],
                }
            )
    for b in range(2, 7):
        b_base = 62 + (b - 1) * 6
        for offset, suffix, unit in ((0, "Power", "kW"), (2, "Voltage", "V"), (4, "Current", "A")):
            regs.append(
                {
                    "Info1": "4",
                    "Info2": str(b_base + offset),
                    "Info3": "F32",
                    "Name": f"PCS1 Branch {b} DC {suffix}",
                    "Tag": "",
                    "CoefA": 1.0,
                    "CoefB": 0.0,
                    "Unit": unit,
                    "Action": "4",
                }
            )
    return regs


def _build_bank1_regs(
    raw: dict[str, list[dict[str, Any]]], used_tags: set[str] | None = None
) -> list[dict[str, Any]]:
    tags = used_tags if used_tags is not None else set()
    regs: list[dict[str, Any]] = []
    for item in raw["bank"]:
        if item["action"] != "0":
            addr = item["addr"]
            regs.append(
                {
                    "Info1": "4",
                    "Info2": str(addr),
                    "Info3": item["dtype"],
                    "Name": f"Bank1 {item['name']}",
                    "Tag": _assign_unique_tag(_BANK_TAG_MAP.get(addr, ""), tags),
                    "CoefA": item["coef_a"],
                    "CoefB": 0.0,
                    "Unit": item["unit"],
                    "Action": item["action"],
                }
            )
    return regs


def _build_rack_cell_regs(
    raw: dict[str, list[dict[str, Any]]], num_cells: int = 1
) -> list[dict[str, Any]]:
    tags: set[str] = set()
    regs: list[dict[str, Any]] = []
    for item in raw["rack"]:
        if item["action"] != "0":
            addr = item["addr"]
            regs.append(
                {
                    "Info1": "4",
                    "Info2": str(addr),
                    "Info3": item["dtype"],
                    "Name": f"Rack {item['name']}",
                    "Tag": _assign_unique_tag(_RACK_TAG_MAP.get(addr, ""), tags),
                    "CoefA": item["coef_a"],
                    "CoefB": 0.0,
                    "Unit": item["unit"],
                    "Action": item["action"],
                }
            )
    for c_idx in range(1, num_cells + 1):
        cell_base = 100 + (c_idx - 1) * 10
        for item in raw["cell"]:
            c_addr = cell_base + (item["addr"] - 100)
            regs.append(
                {
                    "Info1": "4",
                    "Info2": str(c_addr),
                    "Info3": item["dtype"],
                    "Name": f"Cell {c_idx} {item['name']}",
                    "Tag": "",
                    "CoefA": item["coef_a"],
                    "CoefB": 0.0,
                    "Unit": item["unit"],
                    "Action": item["action"],
                }
            )
    return regs


def _build_ac_regs(
    raw: dict[str, list[dict[str, Any]]],
    num_units: int = 1,
    used_tags: set[str] | None = None,
) -> list[dict[str, Any]]:
    tags = used_tags if used_tags is not None else set()
    template = [item for item in raw["ac"] if item["action"] != "0"]
    regs: list[dict[str, Any]] = []
    for i in range(1, num_units + 1):
        base = 15000 + (i - 1) * 50
        for item in template:
            rel = item["addr"] - 15000
            raw_tag = (
                "TEMP" if (i == 1 and rel == 20) else ("HUMIDITY" if (i == 1 and rel == 27) else "")
            )
            regs.append(
                {
                    "Info1": "4",
                    "Info2": str(base + rel),
                    "Info3": item["dtype"],
                    "Name": f"AC{i} {item['name']}",
                    "Tag": _assign_unique_tag(raw_tag, tags),
                    "CoefA": item["coef_a"],
                    "CoefB": 0.0,
                    "Unit": item["unit"],
                    "Action": item["action"],
                }
            )
    return regs


def _build_lc_cooling_regs(
    raw: dict[str, list[dict[str, Any]]],
    num_units: int = 1,
    used_tags: set[str] | None = None,
) -> list[dict[str, Any]]:
    tags = used_tags if used_tags is not None else set()
    template = [item for item in raw["lc_cooling"] if item["action"] != "0"]
    regs: list[dict[str, Any]] = []
    for i in range(1, num_units + 1):
        base = 30000 + (i - 1) * 40
        for item in template:
            rel = item["addr"] - 30000
            raw_tag = "TEMP_AMB" if (i == 1 and rel == 6) else ""
            regs.append(
                {
                    "Info1": "4",
                    "Info2": str(base + rel),
                    "Info3": item["dtype"],
                    "Name": f"LiquidCooling{i} {item['name']}",
                    "Tag": _assign_unique_tag(raw_tag, tags),
                    "CoefA": item["coef_a"],
                    "CoefB": 0.0,
                    "Unit": item["unit"],
                    "Action": item["action"],
                }
            )
    return regs


def _build_meter1_regs(
    raw: dict[str, list[dict[str, Any]]], used_tags: set[str] | None = None
) -> list[dict[str, Any]]:
    tags = used_tags if used_tags is not None else set()
    regs: list[dict[str, Any]] = []
    for item in raw["meter"]:
        if item["action"] != "0":
            addr = item["addr"]
            regs.append(
                {
                    "Info1": "4",
                    "Info2": str(addr),
                    "Info3": item["dtype"],
                    "Name": f"Meter1 {item['name']}",
                    "Tag": _assign_unique_tag(_METER_TAG_MAP.get(addr, ""), tags),
                    "CoefA": item["coef_a"],
                    "CoefB": 0.0,
                    "Unit": item["unit"],
                    "Action": item["action"],
                }
            )
    return regs


def _build_pv1_regs(
    raw: dict[str, list[dict[str, Any]]], used_tags: set[str] | None = None
) -> list[dict[str, Any]]:
    tags = used_tags if used_tags is not None else set()
    regs: list[dict[str, Any]] = []
    for item in raw["pv"]:
        if item["action"] != "0":
            addr = item["addr"]
            if addr in (25068, 25070, 25072) and "2~n" in item["name"]:
                continue
            regs.append(
                {
                    "Info1": "4",
                    "Info2": str(addr),
                    "Info3": item["dtype"],
                    "Name": f"PV1 {item['name']}",
                    "Tag": _assign_unique_tag(_PV_TAG_MAP.get(addr, ""), tags),
                    "CoefA": item["coef_a"],
                    "CoefB": 0.0,
                    "Unit": item["unit"],
                    "Action": item["action"],
                }
            )
    for b in range(2, 7):
        b_base = 25062 + (b - 1) * 6
        for offset, suffix, tag_pref, unit in (
            (0, "Power", "P_DC_MPPT", "kW"),
            (2, "Voltage", "U_DC_MPPT", "V"),
            (4, "Current", "I_DC_MPPT", "A"),
        ):
            regs.append(
                {
                    "Info1": "4",
                    "Info2": str(b_base + offset),
                    "Info3": "F32",
                    "Name": f"PV1 Branch {b} DC {suffix}",
                    "Tag": _assign_unique_tag(f"{tag_pref}_{b}", tags),
                    "CoefA": 1.0,
                    "CoefB": 0.0,
                    "Unit": unit,
                    "Action": "4",
                }
            )
    return regs


def _build_unit1_regs(raw: dict[str, list[dict[str, Any]]]) -> list[dict[str, Any]]:
    """Build unified single-unit Slave ID 1 superset (no duplicate units 2..100)."""
    tags: set[str] = set()
    regs: list[dict[str, Any]] = []
    regs.extend([dict(r) for r in raw["lc_alarms"]])
    regs.extend(_build_pcs1_regs(raw, used_tags=tags))
    regs.extend(_build_bank1_regs(raw, used_tags=tags))
    regs.extend(_build_meter1_regs(raw, used_tags=tags))
    regs.extend(_build_ac_regs(raw, num_units=1, used_tags=tags))
    regs.extend(_build_dio1_regs(raw))
    regs.extend(_build_pv1_regs(raw, used_tags=tags))
    regs.extend(_build_lc_cooling_regs(raw, num_units=1, used_tags=tags))
    regs.sort(key=lambda r: (int(r["Info1"]), int(str(r["Info2"]).split("_", 1)[0])))
    return regs


def generate_mars_requested_definitions(
    xlsx_path: str | Path,
    output_dir: str | Path,
    num_cells: int = 1,
    num_lc: int = 100,
    num_ac: int = 100,
) -> dict[str, Path]:
    """
    Generates the exact Mars Renewable definition files as requested.
    Supports up to 100 Liquid Cooling units and 100 Air Conditioning units.
    Returns dictionary of generated file paths.
    """
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    raw = parse_mars_workbook_all(xlsx_path)
    generated: dict[str, Path] = {}

    lc_regs = _build_ems_regs(raw)
    p1 = out_dir / "MarsRenewable_LocalControler.csv"
    valid, rep = write_definition_file(
        p1, "Modbus", "Inverter", "MarsRenewable", "LocalControler", lc_regs, strict_overlap=True
    )
    if not valid:
        raise ValueError(f"Validation failed for {p1.name}: {rep.issues}")
    generated["MarsRenewable_LocalControler.csv"] = p1

    used_pcs_tags: set[str] = set()
    pcs_bank_regs = (
        [dict(r) for r in raw["lc_alarms"]]
        + _build_dio1_regs(raw)
        + _build_pcs1_regs(raw, used_tags=used_pcs_tags)
        + _build_bank1_regs(raw, used_tags=used_pcs_tags)
    )
    p2 = out_dir / "MarsRenewable_PCS-Bank-Rack.csv"
    valid, rep = write_definition_file(
        p2, "Modbus", "Battery", "MarsRenewable", "PCS-Bank", pcs_bank_regs, strict_overlap=True
    )
    if not valid:
        raise ValueError(f"Validation failed for {p2.name}: {rep.issues}")
    generated["MarsRenewable_PCS-Bank-Rack.csv"] = p2

    rack_cell_regs = _build_rack_cell_regs(raw, num_cells=num_cells)
    p3 = out_dir / "MarsRenewable_Rack-Cell.csv"
    valid, rep = write_definition_file(
        p3, "Modbus", "Battery", "MarsRenewable", "Rack-Cell", rack_cell_regs, strict_overlap=True
    )
    if not valid:
        raise ValueError(f"Validation failed for {p3.name}: {rep.issues}")
    generated["MarsRenewable_Rack-Cell.csv"] = p3

    ac_regs = _build_ac_regs(raw, num_units=num_ac)
    lc_cool_regs = _build_lc_cooling_regs(raw, num_units=num_lc)
    lc_ac_regs = ac_regs + lc_cool_regs

    p4 = out_dir / "MarsRenewable_LC-AC.csv"
    valid, rep = write_definition_file(
        p4, "Modbus", "Inverter", "MarsRenewable", "LC-AC", lc_ac_regs, strict_overlap=True
    )
    if not valid:
        raise ValueError(f"Validation failed for {p4.name}: {rep.issues}")
    generated["MarsRenewable_LC-AC.csv"] = p4

    p4_1unit = out_dir / "MarsRenewable_LC-AC_1Unit.csv"
    lc_ac_1unit = _build_ac_regs(raw, num_units=1) + _build_lc_cooling_regs(raw, num_units=1)
    valid, rep = write_definition_file(
        p4_1unit,
        "Modbus",
        "Inverter",
        "MarsRenewable",
        "LC-AC-1Unit",
        lc_ac_1unit,
        strict_overlap=True,
    )
    if not valid:
        raise ValueError(f"Validation failed for {p4_1unit.name}: {rep.issues}")
    generated["MarsRenewable_LC-AC_1Unit.csv"] = p4_1unit

    p4_lc = out_dir / "MarsRenewable_LC.csv"
    valid, rep = write_definition_file(
        p4_lc,
        "Modbus",
        "Inverter",
        "MarsRenewable",
        "LiquidCooling",
        lc_cool_regs,
        strict_overlap=True,
    )
    if not valid:
        raise ValueError(f"Validation failed for {p4_lc.name}: {rep.issues}")
    generated["MarsRenewable_LC.csv"] = p4_lc

    p4_lc_alias = out_dir / "MarsRenewable_LiquidCooling.csv"
    valid, rep = write_definition_file(
        p4_lc_alias,
        "Modbus",
        "Inverter",
        "MarsRenewable",
        "LiquidCooling",
        lc_cool_regs,
        strict_overlap=True,
    )
    if not valid:
        raise ValueError(f"Validation failed for {p4_lc_alias.name}: {rep.issues}")
    generated["MarsRenewable_LiquidCooling.csv"] = p4_lc_alias

    p4_lc_1u = out_dir / "MarsRenewable_LC_1Unit.csv"
    valid, rep = write_definition_file(
        p4_lc_1u,
        "Modbus",
        "Inverter",
        "MarsRenewable",
        "LiquidCooling-1Unit",
        _build_lc_cooling_regs(raw, num_units=1),
        strict_overlap=True,
    )
    if not valid:
        raise ValueError(f"Validation failed for {p4_lc_1u.name}: {rep.issues}")
    generated["MarsRenewable_LC_1Unit.csv"] = p4_lc_1u

    p4_ac = out_dir / "MarsRenewable_AC.csv"
    valid, rep = write_definition_file(
        p4_ac, "Modbus", "Inverter", "MarsRenewable", "AirCooling", ac_regs, strict_overlap=True
    )
    if not valid:
        raise ValueError(f"Validation failed for {p4_ac.name}: {rep.issues}")
    generated["MarsRenewable_AC.csv"] = p4_ac

    p4_ac_alias = out_dir / "MarsRenewable_AirCooling.csv"
    valid, rep = write_definition_file(
        p4_ac_alias,
        "Modbus",
        "Inverter",
        "MarsRenewable",
        "AirCooling",
        ac_regs,
        strict_overlap=True,
    )
    if not valid:
        raise ValueError(f"Validation failed for {p4_ac_alias.name}: {rep.issues}")
    generated["MarsRenewable_AirCooling.csv"] = p4_ac_alias

    p4_ac_1u = out_dir / "MarsRenewable_AC_1Unit.csv"
    valid, rep = write_definition_file(
        p4_ac_1u,
        "Modbus",
        "Inverter",
        "MarsRenewable",
        "AirCooling-1Unit",
        _build_ac_regs(raw, num_units=1),
        strict_overlap=True,
    )
    if not valid:
        raise ValueError(f"Validation failed for {p4_ac_1u.name}: {rep.issues}")
    generated["MarsRenewable_AC_1Unit.csv"] = p4_ac_1u

    meter_regs = _build_meter1_regs(raw)
    p5 = out_dir / "MarsRenewable_Meter.csv"
    valid, rep = write_definition_file(
        p5, "Modbus", "Meter", "MarsRenewable", "Meter", meter_regs, strict_overlap=True
    )
    if not valid:
        raise ValueError(f"Validation failed for {p5.name}: {rep.issues}")
    generated["MarsRenewable_Meter.csv"] = p5

    pv_regs = _build_pv1_regs(raw)
    p6 = out_dir / "MarsRenewable_PV.csv"
    valid, rep = write_definition_file(
        p6, "Modbus", "Inverter", "MarsRenewable", "PV", pv_regs, strict_overlap=True
    )
    if not valid:
        raise ValueError(f"Validation failed for {p6.name}: {rep.issues}")
    generated["MarsRenewable_PV.csv"] = p6

    return generated


def generate_mars_production_catalog(
    xlsx_path: str | Path,
    production_root: str | Path,
) -> dict[str, Path]:
    """
    Generate the canonical MarsRenewable production catalog (`.csv`, `.ini`, `VERSIONS.json`)
    under `<production_root>/MarsRenewable/<Range>/`.
    """
    prod_root = Path(production_root)
    raw = parse_mars_workbook_all(xlsx_path)

    used_pcs_tags: set[str] = set()
    pcs_bank_regs = (
        [dict(r) for r in raw["lc_alarms"]]
        + _build_dio1_regs(raw)
        + _build_pcs1_regs(raw, used_tags=used_pcs_tags)
        + _build_bank1_regs(raw, used_tags=used_pcs_tags)
    )
    pcs_bank_regs.sort(key=lambda r: (int(r["Info1"]), int(str(r["Info2"]).split("_", 1)[0])))

    specs: list[tuple[str, str, str, str, list[dict[str, Any]]]] = [
        (
            "LocalController_EMS",
            "COM",
            "Logger",
            "LocalController_EMS Generic",
            _build_ems_regs(raw),
        ),
        (
            "LocalController_PCS_Bank",
            "BAT",
            "Battery",
            "LocalController_PCS_Bank Generic",
            pcs_bank_regs,
        ),
        (
            "LocalController_PV",
            "INV",
            "Inverter",
            "LocalController_PV Generic",
            _build_pv1_regs(raw),
        ),
        (
            "LocalController_Meter",
            "MET",
            "Meter",
            "LocalController_Meter Generic",
            _build_meter1_regs(raw),
        ),
        (
            "LocalController_LiquidCooling",
            "OTH",
            "Other",
            "LocalController_LiquidCooling Generic",
            _build_lc_cooling_regs(raw, num_units=1),
        ),
        (
            "LocalController_AirCooling",
            "OTH",
            "Other",
            "LocalController_AirCooling Generic",
            _build_ac_regs(raw, num_units=1),
        ),
        (
            "LocalController_Rack_Cell",
            "BAT",
            "Battery",
            "LocalController_Rack_Cell Generic",
            _build_rack_cell_regs(raw, num_cells=1),
        ),
        (
            "LocalController_Unit1",
            "BAT",
            "Battery",
            "LocalController_Unit1 Generic",
            _build_unit1_regs(raw),
        ),
    ]

    emitted: dict[str, Path] = {}
    for rng_name, prefix, category, model, regs in specs:
        rng_dir = prod_root / "MarsRenewable" / rng_name
        wpm_dir = rng_dir / "WebdynSunPM"
        wsun_dir = rng_dir / "WebdynSun"
        wpm_dir.mkdir(parents=True, exist_ok=True)
        wsun_dir.mkdir(parents=True, exist_ok=True)

        base = f"{prefix}_MarsRenewable_{rng_name}_Generic"
        csv_path = wpm_dir / f"{base}.csv"
        ini_path = wsun_dir / f"{base}.ini"

        valid, rep = write_definition_file(
            csv_path, "Modbus", category, "MarsRenewable", model, regs, strict_overlap=True
        )
        if not valid:
            raise ValueError(f"MarsRenewable {rng_name} CSV validation failed: {rep.issues}")
        ok_csv, issues = verify_file_pillars(csv_path, strict_crlf=True)
        if not ok_csv:
            raise ValueError(f"MarsRenewable {rng_name} failed 5 Pillars: {issues}")

        convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path)
        ok_ini, ini_issues = verify_webdynsun_ini(ini_path)
        if not ok_ini:
            raise ValueError(f"MarsRenewable {rng_name} .ini invalid: {ini_issues}")

        sync_versioning_for_range(rng_dir, update_readme=False)
        emitted[rng_name] = csv_path

    return emitted


def validate_mars_catalog(production_root: Path) -> list[str]:
    """Read-only validator enforcing canonical MarsRenewable structure and metrology invariants."""
    errors: list[str] = []
    if (production_root / "MarsEnergy").exists():
        errors.append(f"stale MarsEnergy directory still present under {production_root}")

    mars_root = production_root / "MarsRenewable"
    if not mars_root.is_dir():
        return errors + [f"missing MarsRenewable root: {mars_root}"]

    actual = {p.name for p in mars_root.iterdir() if p.is_dir()}
    for name in sorted(actual):
        if is_legacy_range(mars_root / name):
            errors.append(f"prohibited Legacy range present: {name}")
        elif name not in CANONICAL_MARS_RANGES:
            errors.append(f"unexpected non-canonical range: {name}")

    for range_name in CANONICAL_MARS_RANGES:
        range_dir = mars_root / range_name
        if range_name not in actual:
            errors.append(f"missing canonical range: {range_name}")
            continue
        csvs = sorted((range_dir / "WebdynSunPM").glob("*.csv"))
        inis = sorted((range_dir / "WebdynSun").glob("*.ini"))
        if len(csvs) != 1:
            errors.append(f"{range_name}: expected one WebdynSunPM CSV, found {len(csvs)}")
        if len(inis) != 1:
            errors.append(f"{range_name}: expected one WebdynSun INI, found {len(inis)}")
        if csvs and inis and csvs[0].stem != inis[0].stem:
            errors.append(f"{range_name}: CSV/INI stem mismatch")
        if csvs:
            errors.extend(_validate_mars_csv(range_name, csvs[0]))
        manifest_path = range_dir / "VERSIONS.json"
        if not manifest_path.is_file():
            errors.append(f"{range_name}: missing VERSIONS.json")
        elif csvs:
            try:
                manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
                rel = f"WebdynSunPM/{csvs[0].name}"
                entry = manifest.get("files", {}).get(rel, {})
                actual_sha = hashlib.sha256(csvs[0].read_bytes()).hexdigest()
                if entry.get("sha256") != actual_sha:
                    errors.append(f"{range_name}: VERSIONS SHA mismatch for {rel}")
            except (OSError, ValueError, TypeError) as exc:
                errors.append(f"{range_name}: invalid VERSIONS.json ({exc})")
    return errors


def _validate_mars_csv(range_name: str, csv_path: Path) -> list[str]:
    """Validate register-level MarsRenewable invariants cleanly."""
    errors: list[str] = []
    try:
        with csv_path.open(encoding="utf-8-sig", newline="") as fp:
            rows = list(csv.reader(fp, delimiter=";"))
    except (OSError, UnicodeError) as exc:
        return [f"{range_name}: cannot read CSV ({exc})"]
    if not rows or len(rows[0]) != 11:
        return [f"{range_name}: CSV header must contain 11 fields"]
    if rows[0][2] != "MarsRenewable":
        errors.append(
            f"{range_name}: header manufacturer must be 'MarsRenewable', got {rows[0][2]!r}"
        )

    occupied: set[tuple[str, ...]] = set()
    seen_tags: set[str] = set()
    for idx, row in enumerate(rows[1:], 1):
        if len(row) != 11:
            errors.append(f"{range_name}: row {idx} has {len(row)} fields")
            continue
        if row[0] != str(idx):
            errors.append(f"{range_name}: row {idx} index {row[0]!r} not sequential")
        if "reserve" in row[5].lower():
            errors.append(f"{range_name}: row {idx} contains reserve entry {row[5]!r}")
        if any((0x00 <= ord(c) < 0x20) or (0x80 <= ord(c) <= 0x9F) for f in row for c in f):
            errors.append(f"{range_name}: row {idx} contains control characters")
        try:
            scale = float(row[7])
            if not math.isfinite(scale) or scale == 0:
                errors.append(f"{range_name}: row {idx} has invalid scale {row[7]!r}")
            elif row[3].strip().upper() == "F32" and abs(scale - 1.0) > 1e-9:
                errors.append(f"{range_name}: row {idx} F32 scale must be 1.000000, got {row[7]!r}")
        except ValueError:
            errors.append(f"{range_name}: row {idx} invalid scale {row[7]!r}")
        tag = row[6].strip()
        if tag:
            if is_canonical_sunpm_tag(tag) and tag in seen_tags:
                errors.append(f"{range_name}: duplicate canonical tag {tag!r} at row {idx}")
            seen_tags.add(tag)
            if tag.startswith("CMD_") and row[10].strip() not in ("0", "1"):
                errors.append(
                    f"{range_name}: row {idx} CMD_ tag {tag!r} has non-write action {row[10]!r}"
                )
        slots = _occupied_slots(row[1], row[2], row[3])
        if not slots or (slots & occupied):
            errors.append(f"{range_name}: row {idx} invalid or overlapping register slots")
        occupied.update(slots)
    return errors


def main(argv: list[str] | None = None) -> None:
    """CLI entry point for generating Mars Renewable WebdynSunPM definitions."""
    layout = PROJECT_LAYOUT
    parser = argparse.ArgumentParser(description="Generate Mars Renewable WebdynSunPM definitions.")
    parser.add_argument("source", nargs="?", default="", help="Optional path to IO list workbook.")
    parser.add_argument("--out-dir", default=str(layout.production), help="Output directory.")
    parser.add_argument(
        "--production-root",
        default="",
        help="Optional production catalog root to populate production/MarsRenewable/<Range>/ pairs.",
    )
    args = parser.parse_args(argv)

    if args.source:
        src_xlsx = Path(args.source)
    else:
        cwd_candidate = Path.cwd() / layout.mars_workbook.name
        src_xlsx = cwd_candidate if cwd_candidate.is_file() else layout.mars_workbook

    if not src_xlsx.is_file():
        print(f"Source workbook not found: {src_xlsx}", file=sys.stderr)
        sys.exit(1)

    if args.production_root:
        prod_root = Path(args.production_root)
        res = generate_mars_production_catalog(src_xlsx, prod_root)
        print(f"Generated {len(res)} MarsRenewable production ranges under {prod_root}")
        return

    dest_dir = Path(args.out_dir)
    dest_dir.mkdir(parents=True, exist_ok=True)
    res = generate_mars_requested_definitions(src_xlsx, dest_dir)
    print(f"Generated {len(res)} Mars Renewable definition(s) in {dest_dir}")


if __name__ == "__main__":
    main()
