#!/usr/bin/env python3
"""Templates, log queue handler, metadata inference, and Excel sheet inspection for GUI."""

from __future__ import annotations

import contextlib
import io
import logging
import os
import queue
import re
import sys
from typing import Any

logger = logging.getLogger("DefFileGenerator.gui")

HAS_OPENPYXL = False
openpyxl: Any = None
try:
    import openpyxl as _openpyxl

    openpyxl = _openpyxl
    HAS_OPENPYXL = True
except ImportError:
    pass


def is_customtkinter_enabled(target: Any, local_flag: bool = True) -> bool:
    """Resolve CustomTkinter availability consistently across gui.py and gui_parts."""
    pinned = getattr(target, "_use_ctk", None)
    if pinned is not None:
        return bool(pinned) and bool(local_flag)
    gui_mod = sys.modules.get("DefFileGenerator.gui")
    if gui_mod is not None:
        return bool(getattr(gui_mod, "HAS_CUSTOMTKINTER", False)) and bool(local_flag)
    return bool(local_flag)


EQUIPMENT_TEMPLATES: dict[str, dict[str, Any]] = {
    "Inverter": {
        "description": "Solar PV Inverter (Active Power, Voltage, Frequency, Energy)",
        "registers": [
            (
                "1",
                "3",
                "40001",
                "U16",
                "",
                "Grid Voltage",
                "U_AC_1",
                "0.100000",
                "0.000000",
                "V",
                "4",
            ),
            (
                "2",
                "3",
                "40002",
                "U16",
                "",
                "Grid Frequency",
                "FREQ",
                "0.010000",
                "0.000000",
                "Hz",
                "4",
            ),
            (
                "3",
                "3",
                "40003",
                "U32_WB",
                "",
                "Active Power",
                "P_AC",
                "1.000000",
                "0.000000",
                "W",
                "4",
            ),
            (
                "4",
                "3",
                "40005",
                "U32_WB",
                "",
                "Total Energy",
                "E_TOT",
                "0.001000",
                "0.000000",
                "kWh",
                "4",
            ),
            (
                "5",
                "3",
                "40007",
                "U16",
                "",
                "Internal Temp",
                "TEMP_INT",
                "0.100000",
                "0.000000",
                "°C",
                "4",
            ),
            (
                "6",
                "3",
                "40008",
                "U16",
                "",
                "Inverter State",
                "STATE",
                "1.000000",
                "0.000000",
                "",
                "4",
            ),
        ],
    },
    "Meter": {
        "description": "Grid / Sub-distribution Power Meter (Energy, Voltage, Current, Cos Phi)",
        "registers": [
            (
                "1",
                "3",
                "30001",
                "F32_WB",
                "",
                "Voltage L1-N",
                "U_AC_1",
                "1.000000",
                "0.000000",
                "V",
                "4",
            ),
            (
                "2",
                "3",
                "30003",
                "F32_WB",
                "",
                "Voltage L2-N",
                "U_AC_2",
                "1.000000",
                "0.000000",
                "V",
                "4",
            ),
            (
                "3",
                "3",
                "30005",
                "F32_WB",
                "",
                "Voltage L3-N",
                "U_AC_3",
                "1.000000",
                "0.000000",
                "V",
                "4",
            ),
            (
                "4",
                "3",
                "30007",
                "F32_WB",
                "",
                "Current Total",
                "I_AC",
                "1.000000",
                "0.000000",
                "A",
                "4",
            ),
            (
                "5",
                "3",
                "30009",
                "F32_WB",
                "",
                "Total Active Power",
                "P_AC",
                "1.000000",
                "0.000000",
                "kW",
                "4",
            ),
            (
                "6",
                "3",
                "30011",
                "F32_WB",
                "",
                "Total Active Energy",
                "E_TOT",
                "1.000000",
                "0.000000",
                "kWh",
                "4",
            ),
        ],
    },
    "Sensor": {
        "description": "Pyranometer / Irradiance & Ambient Temperature Sensor",
        "registers": [
            (
                "1",
                "3",
                "100",
                "F32_WB",
                "",
                "Solar Irradiance",
                "GHI",
                "1.000000",
                "0.000000",
                "W/m²",
                "4",
            ),
            (
                "2",
                "3",
                "102",
                "F32_WB",
                "",
                "Sensor Temperature",
                "TEMP_CELL",
                "1.000000",
                "0.000000",
                "°C",
                "4",
            ),
            (
                "3",
                "3",
                "104",
                "F32_WB",
                "",
                "Ambient Temperature",
                "TEMP_AMB",
                "1.000000",
                "0.000000",
                "°C",
                "4",
            ),
            (
                "4",
                "3",
                "106",
                "U16",
                "",
                "Sensor Status",
                "STATE",
                "1.000000",
                "0.000000",
                "",
                "4",
            ),
        ],
    },
    "Battery": {
        "description": "Battery Energy Storage System (BESS - SOC, SOH, Voltage, Current, Temp)",
        "registers": [
            (
                "1",
                "3",
                "50001",
                "U16",
                "",
                "State of Charge",
                "SOC",
                "0.100000",
                "0.000000",
                "%",
                "4",
            ),
            (
                "2",
                "3",
                "50002",
                "U16",
                "",
                "State of Health",
                "SOH",
                "0.100000",
                "0.000000",
                "%",
                "4",
            ),
            (
                "3",
                "3",
                "50003",
                "U16",
                "",
                "DC Battery Voltage",
                "U_DC",
                "0.100000",
                "0.000000",
                "V",
                "4",
            ),
            (
                "4",
                "3",
                "50004",
                "I16",
                "",
                "DC Battery Current",
                "I_DC",
                "0.100000",
                "0.000000",
                "A",
                "4",
            ),
            (
                "5",
                "3",
                "50005",
                "I16",
                "",
                "DC Battery Power",
                "P_DC",
                "1.000000",
                "0.000000",
                "kW",
                "4",
            ),
            (
                "6",
                "3",
                "50006",
                "I16",
                "",
                "Battery Max Temp",
                "TEMP_MAX",
                "0.100000",
                "0.000000",
                "°C",
                "4",
            ),
        ],
    },
    "WeatherStation": {
        "description": "Complete Meteorological Station (Irradiance, Wind Speed, Wind Direction, Rain, Humidity)",
        "registers": [
            (
                "1",
                "3",
                "1",
                "U16",
                "",
                "Global Horizontal Irradiance",
                "GHI",
                "1.000000",
                "0.000000",
                "W/m²",
                "4",
            ),
            (
                "2",
                "3",
                "2",
                "U16",
                "",
                "Plane of Array Irradiance",
                "POA",
                "1.000000",
                "0.000000",
                "W/m²",
                "4",
            ),
            (
                "3",
                "3",
                "3",
                "U16",
                "",
                "Wind Speed",
                "WIND_SPEED",
                "0.100000",
                "0.000000",
                "m/s",
                "4",
            ),
            (
                "4",
                "3",
                "4",
                "U16",
                "",
                "Wind Direction",
                "WIND_BEARING",
                "1.000000",
                "0.000000",
                "°",
                "4",
            ),
            (
                "5",
                "3",
                "5",
                "I16",
                "",
                "Ambient Temp",
                "TEMP_AMB",
                "0.100000",
                "0.000000",
                "°C",
                "4",
            ),
            (
                "6",
                "3",
                "6",
                "U16",
                "",
                "Relative Humidity",
                "HUMIDITY",
                "0.100000",
                "0.000000",
                "%",
                "4",
            ),
        ],
    },
    "Generic": {
        "description": "Generic Modbus RTU / TCP Device Template",
        "registers": [
            ("1", "3", "1", "U16", "", "Sample Variable 1", "", "1.000000", "0.000000", "", "4"),
            ("2", "3", "2", "U16", "", "Sample Variable 2", "", "1.000000", "0.000000", "", "4"),
            ("3", "3", "3", "U32_WB", "", "Sample Counter 3", "", "1.000000", "0.000000", "", "4"),
        ],
    },
}


class QueueLogHandler(logging.Handler):
    """Thread-safe logging handler routing records into a queue for UI display."""

    def __init__(self, log_queue: queue.Queue[tuple[str, str]]):
        super().__init__()
        self.log_queue = log_queue

    def emit(self, record: logging.LogRecord) -> None:
        msg = self.format(record)
        try:
            self.log_queue.put_nowait((record.levelname, msg))
        except queue.Full:
            with contextlib.suppress(queue.Empty):
                self.log_queue.get_nowait()
            with contextlib.suppress(queue.Full):
                self.log_queue.put_nowait((record.levelname, msg))


def _has_meta_token(text: str, kw: str) -> bool:
    return bool(re.search(rf"(?<![a-z0-9]){re.escape(kw)}(?![a-z0-9])", text))


def infer_metadata_from_path(file_path: str) -> dict[str, str]:
    """
    User-friendly heuristic auto-detection of Manufacturer, Model, Category,
    Protocol, and suggested canonical Webdyn filename from file and parent folder names.
    """
    base_name = os.path.splitext(os.path.basename(file_path))[0]
    parent_name = os.path.basename(os.path.dirname(file_path))
    path_context = f"{parent_name} {base_name}".lower()

    # 1. Manufacturer detection (word-boundary / token match on parent + filename)
    mfg_patterns = [
        (
            "MarsRenewable",
            [
                "marslocalcontroller",
                "marsrenewable",
                "mars_renewable",
                "marsenergy",
                "mars_energy",
                "mars",
            ],
        ),
        ("Huawei", ["huawei", "sun2000"]),
        ("SMA", ["sma", "sunnytripower", "stp", "sb3"]),
        ("Sungrow", ["sungrow", "sg1", "sg2", "sg3", "lc3000"]),
        ("Delta", ["delta", "m70a", "m100a", "m15a"]),
        ("ABB", ["abb", "powerone", "pvs"]),
        ("Kaco", ["kaco", "blueplanet"]),
        ("Fronius", ["fronius", "symo"]),
        ("Alro Solar", ["alro", "alrosolar"]),
        ("AP Systems", ["ap system", "apsystem", "apsystems", "altenergy", "yc600", "ds3"]),
        ("Schneider", ["schneider", "iem3", "iem2"]),
        ("Socomec", ["socomec", "diris"]),
        ("Janitza", ["janitza", "umg"]),
        ("GoodWe", ["goodwe"]),
        ("Growatt", ["growatt"]),
        ("Fox ESS", ["fox ess", "foxess"]),
        ("Hukseflux", ["hukseflux", "sr20", "sr30", "sr05"]),
    ]

    detected_mfg = ""
    for name, keywords in mfg_patterns:
        if any(_has_meta_token(path_context, kw) for kw in keywords):
            detected_mfg = name
            break

    if not detected_mfg:
        if parent_name and parent_name.lower() not in (
            "sources",
            "source",
            "downloads",
            "desktop",
            "documents",
        ):
            detected_mfg = parent_name
        else:
            parts = re.split(r"[_\-\s]+", base_name)
            detected_mfg = parts[0].capitalize() if parts else "Equipment"

    # 2. Category detection (check tracker before rack, using token boundaries)
    if any(_has_meta_token(path_context, k) for k in ["tracker", "suiveur"]):
        category = "Tracker"
    elif detected_mfg == "MarsRenewable" or any(
        _has_meta_token(path_context, k)
        for k in ["bess", "battery", "batterie", "rack", "cell", "bms", "ems", "mars"]
    ):
        category = "Battery"
    elif any(
        _has_meta_token(path_context, k)
        for k in ["meter", "compteur", "mtr", "janitza", "socomec", "iem"]
    ):
        category = "Meter"
    elif any(
        _has_meta_token(path_context, k)
        for k in ["sensor", "capteur", "pyranometre", "hukseflux", "weather", "meteo"]
    ):
        category = "Sensor"
    elif any(
        _has_meta_token(path_context, k)
        for k in ["inverter", "onduleur", "inv", "sun2000", "sunny", "flex"]
    ):
        category = "Inverter"
    else:
        category = "Inverter"

    # 3. Protocol detection
    if "tcp" in path_context:
        protocol = "modbusTCP"
    elif "rtu" in path_context:
        protocol = "modbusRTU"
    else:
        protocol = "Modbus"

    # 4. Model detection
    clean_model = base_name
    for kw in [
        "_IO List",
        "_ModbusTCP",
        "_ModbusRTU",
        "_Modbus",
        "ModbusTCP",
        "ModbusRTU",
        "Modbus Interface",
        "Communication Protocol",
        "Modbus",
        "IO List",
    ]:
        clean_model = re.sub(kw, "", clean_model, flags=re.IGNORECASE)
    clean_model = clean_model.strip(" _-")
    if not clean_model:
        clean_model = base_name

    # 5. Output file suggestion following canonical Webdyn convention: CAT_MFG_MODEL.csv
    safe_mfg = re.sub(r"[^a-zA-Z0-9]", "", detected_mfg)
    safe_model = re.sub(r"[^a-zA-Z0-9_.]", "_", clean_model)
    dir_name = os.path.dirname(file_path) or os.getcwd()
    prefix_map = {
        "Inverter": "INV",
        "Meter": "MET",
        "Sensor": "SEN",
        "Battery": "BAT",
        "Communication": "COM",
        "Logger": "COM",
        "Other": "OTH",
        "Io": "OTH",
    }
    canonical_prefix = prefix_map.get(category, category.upper()[:3])
    suggested_filename = f"{canonical_prefix}_{safe_mfg}_{safe_model}.csv"
    suggested_out_path = os.path.join(dir_name, suggested_filename)

    return {
        "manufacturer": detected_mfg,
        "model": clean_model,
        "category": category,
        "protocol": protocol,
        "output_path": suggested_out_path,
    }


def _inspect_excel_sheets(file_path: str) -> list[str]:
    """Inspects sheet names of an Excel workbook safely with archive size bounds."""
    gui_mod = sys.modules.get("DefFileGenerator.gui")
    use_opx = (
        getattr(gui_mod, "HAS_OPENPYXL", HAS_OPENPYXL) if gui_mod is not None else HAS_OPENPYXL
    )
    opx = getattr(gui_mod, "openpyxl", openpyxl) if gui_mod is not None else openpyxl
    if not use_opx or opx is None or not os.path.exists(file_path):
        return []
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".xls":
        try:
            import xlrd  # type: ignore[import-untyped]

            from DefFileGenerator.extractor import _read_excel_data

            raw_bytes = _read_excel_data(file_path)
            book = xlrd.open_workbook(file_contents=raw_bytes)
            return list(book.sheet_names())
        except Exception as exc:
            logger.warning("Could not read .xls sheets from %s: %s", file_path, exc)
            return []
    if ext not in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        return []
    wb = None
    try:
        from DefFileGenerator.extractor import _check_excel_archive, _read_excel_data

        raw_bytes = _read_excel_data(file_path)
        _check_excel_archive(raw_bytes)
        wb = opx.load_workbook(io.BytesIO(raw_bytes), read_only=True)
        return list(wb.sheetnames)
    except Exception as exc:
        logger.warning("Could not read Excel sheets from %s: %s", file_path, exc)
        return []
    finally:
        if wb is not None:
            with contextlib.suppress(Exception):
                wb.close()
