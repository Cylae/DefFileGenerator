#!/usr/bin/env python3
"""
Universal Range Consolidator & Generic Definition Deduplication Engine.

Enforces the repository-wide canonical Webdyn catalog invariant:
    <root>/<Manufacturer>/<Range>/
        WebdynSunPM/<PREFIX>_<Manufacturer>_<Range>_Generic.csv
        WebdynSun/<PREFIX>_<Manufacturer>_<Range>_Generic.ini
        sources/

Responsibilities:
- Normalize manufacturer aliases and classify equipment ranges cleanly.
- Consolidate duplicate/clone/versioned/subset CSVs within each range into one
  validated Generic definition pair (.csv + .ini) without introducing address overlaps
  or type/scaling conflicts.
- Collapse exact-body duplicate range folders within the same manufacturer.
"""

from __future__ import annotations

import csv
import hashlib
import logging
import math
import os
import re
import shutil
import stat
import sys
import threading
from collections import defaultdict
from collections.abc import Callable
from collections.abc import Generator as AbcGenerator
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import DefinitionIndex, iter_definition_csvs, staged_text_output
from DefFileGenerator.production_governor import VALID_ACTIONS, verify_file_pillars
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini

VALID_PREFIXES = ("INV", "MET", "SEN", "BAT", "COM", "OTH")
LEGACY_RANGE_PREFIX = "Legacy_"
PREFIX_PRIORITY: dict[str, int] = {
    "INV": 6,
    "BAT": 5,
    "MET": 4,
    "SEN": 3,
    "COM": 2,
    "OTH": 1,
}
PREFIX_TO_CATEGORY: dict[str, str] = {
    "INV": "Inverter",
    "MET": "Meter",
    "SEN": "Sensor",
    "BAT": "Battery",
    "COM": "Logger",
    "OTH": "Other",
}

MANUFACTURER_ALIASES: dict[str, str] = {
    "foxess": "FoxESS",
    "fox_ess": "FoxESS",
    "fox ess": "FoxESS",
    "goodwe": "GoodWe",
    "goodwee": "GoodWe",
    "carlo": "CarloGavazzi",
    "carlogavazzi": "CarloGavazzi",
    "carlo_gavazzi": "CarloGavazzi",
    "carlo gavazzi": "CarloGavazzi",
    "marsenergy": "MarsRenewable",
    "mars_energy": "MarsRenewable",
    "marsrenewable": "MarsRenewable",
    "mars_renewable": "MarsRenewable",
    "mars renewable": "MarsRenewable",
    "schneider": "Schneider",
    "schneider_electric": "Schneider",
    "sma": "SMA",
    "abb": "ABB",
    "powerone": "ABB",
    "power-one": "ABB",
    "huawei": "Huawei",
    "huwai": "Huawei",
    "solplanet": "Solplanet",
    "sungrow": "Sungrow",
    "growatt": "Growatt",
    "fronius": "Fronius",
    "solaredge": "SolarEdge",
    "socomec": "Socomec",
    "chint": "Chint",
    "chint power": "Chint",
    "dyness": "Dyness",
    "dyness battery": "Dyness",
    "dyness_battery": "Dyness",
    "x7": "X7",
    "kaco": "Kaco",
    "ingeteam": "Ingeteam",
    "delta": "Delta",
    "deltaohm": "DeltaOhm",
    "solis": "Solis",
    "ginlong_solis": "Solis",
    "saj": "SAJ",
    "janitza": "Janitza",
    "legrand": "Legrand",
    "cyberpower": "CyberPower",
    "acrel": "Acrel",
    "victron": "Victron",
    "deye": "Deye",
    "deye inverter": "Deye",
    "kehua": "Kehua",
    "sofarsolar": "SofarSolar",
    "solax": "SolaX",
    "solax_x1_x3_generic": "SolaX",
    "a_eberle": "AEberle",
    "aeberle": "AEberle",
    "ecs_optec": "EcsOptec",
    "ecsoptec": "EcsOptec",
    "meier_nt": "MeierNT",
    "meiernt": "MeierNT",
    "kostal": "Kostal",
    "webdyn": "Webdyn",
    "alrosolar": "AlroSolar",
    "alro solar": "AlroSolar",
    "hoymiles": "Hoymiles",
    "hyxi": "Hyxi",
    "hyxipower": "Hyxi",
    "kippzonen": "KippZonen",
    "kipp_zonen": "KippZonen",
    "slenergy": "SLEnergy",
    "answerdrives": "AnswerDrives",
    "chauvinarnoux": "ChauvinArnoux",
    "chauvin-arnoux": "ChauvinArnoux",
    "cefem": "Cefem",
}


_SUPPRESS_TLS = threading.local()
_FILTER_LOCK = threading.Lock()
_FILTER_INSTALLED = False


class _ThreadLocalSuppressFilter(logging.Filter):
    def filter(self, record: logging.LogRecord) -> bool:
        return not getattr(_SUPPRESS_TLS, "active", False)


@contextmanager
def _suppress_thread_logs() -> AbcGenerator[None, None, None]:
    global _FILTER_INSTALLED
    if not _FILTER_INSTALLED:
        with _FILTER_LOCK:
            if not _FILTER_INSTALLED:
                logging.getLogger().addFilter(_ThreadLocalSuppressFilter())
                _FILTER_INSTALLED = True
    prev = getattr(_SUPPRESS_TLS, "active", False)
    _SUPPRESS_TLS.active = True
    try:
        yield
    finally:
        _SUPPRESS_TLS.active = prev


def _handle_remove_readonly(func: Callable[[str], Any], path: str, exc: BaseException) -> None:
    if isinstance(exc, PermissionError):
        if not Path(path).is_symlink():
            os.chmod(path, stat.S_IWRITE)
        func(path)
        return
    raise exc


def _rmtree_safe(target: Path) -> bool:
    """Remove *target* recursively with Windows read-only recovery; return True if removed."""
    try:
        if sys.version_info >= (3, 12):
            shutil.rmtree(target, onexc=_handle_remove_readonly)
        else:
            shutil.rmtree(
                target,
                onerror=lambda func, path, info: _handle_remove_readonly(func, path, info[1]),
            )
    except FileNotFoundError:
        return True
    except OSError as exc:
        logging.warning("Failed to remove directory %s: %s", target, exc)
    return not target.exists()


@dataclass(slots=True)
class ConsolidatedRangeResult:
    """Outcome summary for consolidating one manufacturer/range directory."""

    manufacturer: str
    range_name: str
    output_csv: Path
    output_ini: Path | None
    source_count: int
    register_count: int
    merged_extra_rows: int
    skipped_conflicts: int


def safe_dir_token(raw: str) -> str:
    """Sanitize an arbitrary label into a filesystem-safe ASCII path component."""
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", raw.strip()).strip("_.")
    return cleaned or "General"


def canonical_manufacturer(raw_mfg: str, csv_header_mfg: str = "", filename: str = "") -> str:
    """Resolve a vendor name/header/filename into its canonical PascalCase folder."""
    fn_lower = filename.lower()
    if fn_lower.startswith(("marslocalcontroller", "marsrenewable", "marsenergy")):
        return "MarsRenewable"
    if fn_lower.startswith(("foxess_", "fox_ess_")):
        return "FoxESS"
    for candidate in (raw_mfg, csv_header_mfg):
        c = candidate.strip()
        if not c or c.lower() in {
            "unknown",
            "generic",
            "manufacturer",
            "vendor",
            "5",
            "k",
            "map",
            "power",
        }:
            continue
        key = c.lower().replace("-", "_")
        if key in MANUFACTURER_ALIASES:
            return MANUFACTURER_ALIASES[key]
        if c.lower() in MANUFACTURER_ALIASES:
            return MANUFACTURER_ALIASES[c.lower()]
        return safe_dir_token(c)
    return "Generic"


def _canonical_foxess_range(name: str) -> str:
    u = name.upper()
    if "P3_H3_SMART_COMMON" in u or ("P3" in u and "H3" in u and "SMART" in u):
        return "P3_H3_Smart_Common"
    if "P3_H3_PRO" in u or "P3_H3PRO" in u or "P3H3" in u:
        return "P3_H3_Pro"
    if "H3_PRO" in u or "H3PRO" in u:
        return "H3_Pro"
    if "P3_PRO" in u or "P3PRO" in u:
        return "P3_Pro"
    if "BATTERY_HV" in u or "ECS_EP" in u or "MIRA" in u:
        return "Battery_HV_ECS_EP_Mira"
    if "METER_CT" in u:
        return "Meter_CT"
    if "SENSOR_ENV" in u:
        return "Sensor_Environment"
    if "H1_G1" in u or "AC1" in u or "AIO_H1" in u or "AIO-H1" in u:
        return "H1_G1_AC1"
    if "H1_G2" in u or "H1G2" in u or "H1_P1" in u:
        return "H1_G2_P1"
    if "H1_US" in u or "H1US" in u:
        return "H1_US"
    if "H3_SMART" in u or "H3SMART" in u:
        return "H3_Smart"
    if re.search(r"(?:^|_)P3(?:_GENERIC)?$", u) or "P3_SMART" in u or "P3SMART" in u:
        return "P3"
    if "H3_AC3" in u or "AIO_H3" in u or "AIO-H3" in u or re.search(r"(?:^|_)H3(?:_GENERIC)?$", u):
        return "H3"
    if "KH_SERIES" in u or u.startswith("KH"):
        return "KH_Series"
    if "R_V_H3PLUS" in u or "RV_H3PLUS" in u or "H3PLUS" in u or "GMAXPLUS" in u:
        return "R_V_H3plus_GmaxPlus"
    if "G-MAX" in u or "G_MAX" in u or "GMAX" in u:
        return "G_MAX"
    if "RSERIES" in u or "R_SERIES" in u or "MODBUS_PROTOCOL" in u:
        return "R_Series"
    return "General"


def canonical_range(mfg: str, filename: str, model_hdr: str = "") -> str:
    """Classify an equipment definition into a canonical non-overlapping range folder."""
    stem = Path(filename).stem
    if mfg == "FoxESS":
        return _canonical_foxess_range(stem)
    if mfg == "X7":
        return "X7_BESS"
    if mfg == "Dyness":
        return "DH_Series"

    parts = stem.split("_")
    if len(parts) >= 3 and parts[0].upper() in (*VALID_PREFIXES, "WPM"):
        rest = "_".join(parts[2:])
    elif len(parts) >= 2 and parts[0].upper() in {
        "FOXESS",
        "FOX",
        "DYNESS",
        "X7",
        "MARS",
        "MARSRENEWABLE",
    }:
        rest = "_".join(parts[1:])
    else:
        rest = stem

    u = rest.upper()

    if mfg == "MarsRenewable":
        if "UNIT1" in u or "ALLINONE" in u or "ALL_IN_ONE" in u or u in {"WEBDYN"}:
            return "LocalController_Unit1"
        if "COMMANDES" in u or "EMS" in u or u in {"LOCALCONTROLER", "LOCALCONTROLLER"}:
            return "LocalController_EMS"
        if "PCS" in u and ("BANK" in u or "RACK" in u):
            return "LocalController_PCS_Bank"
        if "RACK" in u or "CELL" in u:
            return "LocalController_Rack_Cell"
        if "LC-AC" in u or "LC_AC" in u or "LIQUIDCOOLING-AC" in u:
            return "LocalController_LC_AC"
        if "AIRCOOLING" in u or u in {"AC", "AC_1UNIT"} or u.endswith("_AC"):
            return "LocalController_AirCooling"
        if "LIQUIDCOOLING" in u or u in {"LC", "LC_1UNIT"} or u.endswith("_LC"):
            return "LocalController_LiquidCooling"
        if "METER" in u:
            return "LocalController_Meter"
        if "_PV" in u or u.endswith("PV"):
            return "LocalController_PV"
        return "LocalController_Unit1"

    if mfg == "Socomec":
        if "DIGIWARE" in u:
            return "Diris_Digiware"
        if "DIRIS_B" in u or "DIRIS-B" in u or "_B10" in u or "_B30" in u:
            return "Diris_B"
        if "DIRIS" in u:
            return "Diris_A"
        if "E5" in u:
            return "Countis_E5x"
        if "E3" in u or "E4" in u:
            return "Countis_E3x_E4x"
        if "E2" in u:
            return "Countis_E2x"
        if "E0" in u or "E1" in u:
            return "Countis_E0x_E1x"

    if mfg == "SMA":
        if "STP_X" in u or "TRIPOWER_X" in u or "TRIPOWERX" in u:
            return "Sunny_Tripower_X"
        if "SE40" in u or "SMARTENERGY" in u or "SMART_ENERGY" in u:
            return "Sunny_Tripower_SE"
        if "CORE1" in u or "50-41" in u:
            return "Sunny_Tripower_Core1"
        if "CORE2" in u or "110-60" in u:
            return "Sunny_Tripower_Core2"
        if "125-70" in u or "SHP" in u:
            return "Sunny_Tripower_SHP"
        if "WEBBOX" in u:
            return "Webbox"
        if "STORAGE" in u:
            return "Sunny_Central_Storage"
        if "CENTRAL" in u or "SC2" in u:
            return "Sunny_Central"

    if mfg == "Chint":
        if "DTSU666-H" in u or "DTSU666_H" in u:
            return "DTSU666_H"
        if "DTSU" in u:
            return "DTSU666"
        if "DDSU666" in u:
            return "DDSU666"
        if "NM8N" in u:
            return "NM8N_MCCB"

    if mfg == "CarloGavazzi":
        if any(x in u for x in ("EM330", "EM340", "ET330", "ET340")):
            return "EM3xx_ET3xx"
        if any(x in u for x in ("EM111", "EM112", "ET112")):
            return "EM11x_ET11x"
        if any(x in u for x in ("EM530", "EM540")):
            return "EM530_EM540"
        if any(x in u for x in ("EM24", "EM300", "ET300")):
            return "EM24_EM300"

    if mfg == "ABB":
        if "PVI-110" in u or "PVI110" in u or "110_275" in u:
            return "PVI-110_275"
        if "PVI-50" in u or "PVI50" in u or "50_60" in u:
            return "PVI-50_60"
        if "10.0_ET" in u or "MODBUS_PVI" in u:
            return "Modbus_PVI"
        if "TRIO-50" in u or "TRIO_50" in u:
            return "TRIO_50"
        if "TRIO" in u:
            return "TRIO_20_27_6"
        if "PVS100" in u or "PVS-100" in u:
            return "PVS100_120"
        if "PVS800" in u:
            return "PVS800"

    range_rules: tuple[tuple[str, str], ...] = (
        ("SUN2000-100", "SUN2000_M0_M2"),
        ("SUN2000-50", "SUN2000_M0_M2"),
        ("SUN2000-33", "SUN2000_M0_M2"),
        ("SUN2000-30", "SUN2000_M3_MA"),
        ("SUN2000-V4", "SUN2000_V4"),
        ("SUN2000", "SUN2000"),
        ("LUNA2000", "LUNA2000"),
        ("SMARTLOGGER", "SmartLogger"),
        ("DTSU666-H", "DTSU666_H"),
        ("SUNNYTRIPOWER", "Sunny_Tripower"),
        ("SUNNY_TRIPOWER", "Sunny_Tripower"),
        ("STP", "Sunny_Tripower"),
        ("SUNNYBOY", "Sunny_Boy"),
        ("SUNNY_BOY", "Sunny_Boy"),
        ("TERRA", "Terra_AC_Charger"),
        ("B21", "B21_B23_B24"),
        ("M4M", "M4M"),
        ("M2M", "M2M"),
        ("EM210", "EM210"),
        ("EM271", "EM271"),
        ("PM5000", "PM5000_IEM3000"),
        ("IEM3000", "PM5000_IEM3000"),
        ("SYMO", "Symo_Primo_Gen24"),
        ("GEN24", "Symo_Primo_Gen24"),
        ("VERTO", "Verto_Inverter"),
        ("SMART_METER", "Smart_Meter"),
        ("ASW", "ASW_Series"),
        ("AILOGGER", "Ai_Logger"),
        ("AI-LOGGER", "Ai_Logger"),
        ("SG_SERIES", "SG_Series"),
        ("SMT_SERIES", "SMT_Series"),
        ("ET_SERIES", "ET_Series"),
        ("LYNX", "Lynx_Home"),
        ("MAX_SERIES", "MAX_Series"),
        ("SE_SERIES", "SE_Series"),
        ("SOLARGATE", "Solargate"),
        ("CPSPV120", "CPSPV120K_140K"),
        ("CPSHB6000", "CPSHB6000"),
        ("DH100", "DH_Series"),
        ("DH200", "DH_Series"),
        ("DH_SERIES", "DH_Series"),
    )
    for needle, target_range in range_rules:
        if needle in u:
            return target_range

    clean = re.sub(
        r"(_?(GENERIC|INVERTER|METER|BATTERY|BMS|EMS|STORAGE|ALL_IN_ONE|ALLINONE|MODBUS|RTU|TCP|FLOAT|INTSF|INT_SF|SUNSPEC|WEBP|ORI|EN_COURS|NOBITFIELD|V\d+(?:\.\d+)*))$",
        "",
        rest,
        flags=re.IGNORECASE,
    )
    tokens = [t for t in clean.split("_") if t]
    range_name = safe_dir_token("_".join(tokens[:2]) if tokens else model_hdr or "General")
    if is_legacy_range(Path(range_name)):
        return range_name.replace("_", "-")
    return range_name


def _parse_addr_int(addr_part: str) -> int | None:
    norm = Generator.normalize_address_val(addr_part)
    if not norm or not norm.isdigit():
        return None
    return int(norm)


def _occupied_bitmasks(fc: str, addr_str: str, dtype: str) -> dict[tuple[str, int], int]:
    """Compute compact bitmask slots keyed by ``(fc, word_addr)`` for overlap detection."""
    s = addr_str.strip()
    if "_" in s:
        base_s, extra_s = s.split("_", 1)
        base_i = _parse_addr_int(base_s)
        if base_i is None:
            return {}
        if dtype.upper() in ("STRING", "STR", "RAW") or dtype.upper().startswith("STR"):
            try:
                word_cnt = max(1, (max(1, int(extra_s)) + 1) // 2)
            except ValueError:
                word_cnt = 1
            return {(fc, base_i + off): 0xFFFF for off in range(word_cnt)}
        parts = extra_s.split("_")
        if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
            start_bit = int(parts[0])
            bit_len = max(1, int(parts[1]))
            mask = 0
            for bit in range(start_bit, min(64, start_bit + bit_len)):
                mask |= 1 << bit
            return {(fc, base_i): mask} if mask else {}
        if len(parts) == 1 and parts[0] in ("0", "1"):
            byte_start = int(parts[0]) * 8
            return {(fc, base_i): 0xFF << byte_start}
        return {(f"B:{fc}:{extra_s}", base_i): 1}
    base_i = _parse_addr_int(s)
    if base_i is None:
        return {}
    width = Generator.get_register_count(dtype, s)
    return {(fc, base_i + off): 0xFFFF for off in range(width)}


def _bitmasks_overlap(
    occupied: dict[tuple[str, int], int], candidate: dict[tuple[str, int], int]
) -> bool:
    for key, mask in candidate.items():
        if occupied.get(key, 0) & mask:
            return True
    return False


def _merge_bitmasks(
    occupied: dict[tuple[str, int], int], candidate: dict[tuple[str, int], int]
) -> None:
    for key, mask in candidate.items():
        occupied[key] = occupied.get(key, 0) | mask


def _occupied_slots(fc: str, addr_str: str, dtype: str) -> set[tuple[str, ...]]:
    """Compute exact bit-level non-overlapping slot keys for a register row."""
    masks = _occupied_bitmasks(fc, addr_str, dtype)
    slots: set[tuple[str, ...]] = set()
    for (key_fc, word_addr), mask in masks.items():
        if key_fc.startswith("B:"):
            _, orig_fc, extra_s = key_fc.split(":", 2)
            slots.add(("B", orig_fc, str(word_addr), extra_s))
            continue
        rem = mask
        while rem:
            lsb = rem & -rem
            bit = lsb.bit_length() - 1
            slots.add(("BIT", key_fc, str(word_addr), str(bit)))
            rem ^= lsb
    return slots


def _read_csv_rows(path: Path) -> tuple[list[str], list[list[str]]]:
    try:
        text = path.read_text(encoding="utf-8-sig", errors="replace").replace("\x00", "")
        reader = list(csv.reader(text.splitlines(), delimiter=";"))
    except (OSError, csv.Error, UnicodeError):
        return [], []
    if not reader:
        return [], []
    hdr = reader[0]
    rows = [r for r in reader[1:] if any(c.strip() for c in r)]
    return hdr, rows


def _score_csv_candidate(path: Path, rows: list[list[str]]) -> float:
    with _suppress_thread_logs():
        ok_pillars, _ = verify_file_pillars(path, strict_crlf=False)
    score = 1000.0 if ok_pillars else 0.0
    stem_u = path.stem.upper()
    prefix = stem_u.split("_", 1)[0]
    score += PREFIX_PRIORITY.get(prefix, 0) * 25.0
    if "ALLINONE" in stem_u or "ALL_IN_ONE" in stem_u:
        score += 180.0
    if "GENERIC" in stem_u:
        score += 120.0
    if "FLOAT" in stem_u:
        score += 40.0
    if "V4" in stem_u or "V2" in stem_u or "V1.23" in stem_u:
        score += 20.0
    if any(bad in stem_u for bad in ("EN_COURS", "NOBITFIELD", "_ORI", "1UNIT", "_TEST")):
        score -= 150.0
    tag_count = sum(1 for r in rows if len(r) > 6 and r[6].strip())
    score += min(len(rows), 5000) * 0.05 + min(tag_count, 500) * 0.1
    return score


def _normalize_row(row: list[str], seen_tags: set[str]) -> list[str] | None:
    if len(row) < 6:
        return None
    padded = (row + [""] * 11)[:11]
    fc = padded[1].strip()
    addr = padded[2].strip()
    raw_type = padded[3].strip()
    norm_type = Generator.normalize_type(raw_type) or raw_type.upper() or "U16"
    scale_factor = Generator.sanitize_csv_field(padded[4].strip())
    var_name = Generator.sanitize_csv_field(padded[5].strip()) or "Register"
    tag = Generator.sanitize_csv_field(padded[6].strip())
    if tag:
        if tag in seen_tags:
            tag = ""
        else:
            seen_tags.add(tag)

    def _fmt(v: str, default: str) -> str:
        if not v:
            return default
        try:
            fval = float(v)
            if not math.isfinite(fval):
                return default
            if fval != 0.0 and abs(fval) < 5e-7:
                return f"{fval:.6g}"
            return f"{fval:.6f}"
        except ValueError:
            return default

    coef_a = _fmt(padded[7].strip(), "1.000000")
    coef_b = _fmt(padded[8].strip(), "0.000000")
    unit = Generator.sanitize_unit(padded[9].strip())
    raw_action = padded[10].strip()
    action = raw_action if raw_action in VALID_ACTIONS else "4"
    return [
        padded[0],
        fc,
        addr,
        norm_type,
        scale_factor,
        var_name,
        tag,
        coef_a,
        coef_b,
        unit,
        action,
    ]


def consolidate_range_csvs(
    csv_paths: list[Path],
    range_dir: Path,
    mfg: str,
    rng: str,
    *,
    generate_ini: bool = True,
) -> ConsolidatedRangeResult | None:
    """Merge compatible registers from N CSVs in a range into ONE Generic CSV + .ini pair."""
    if not csv_paths:
        return None

    parsed: list[tuple[float, Path, list[str], list[list[str]]]] = []
    for p in csv_paths:
        hdr, rows = _read_csv_rows(p)
        if not hdr or not rows:
            continue
        parsed.append((_score_csv_candidate(p, rows), p, hdr, rows))

    if not parsed:
        return None

    parsed.sort(key=lambda item: (-item[0], len(item[1].name), item[1].name))
    _, anchor_path, anchor_hdr, _ = parsed[0]

    # Keep anchor's functional prefix (never let a minor sub-file hijack an AllInOne/Generic anchor).
    # Only upgrade from OTH when a domain-specific prefix exists among siblings.
    anchor_prefix = anchor_path.stem.split("_", 1)[0].upper()
    if anchor_prefix in ("INV", "BAT", "MET", "SEN", "COM"):
        best_prefix = anchor_prefix
    else:
        prefixes = [p.stem.split("_", 1)[0].upper() for _, p, _, _ in parsed]
        best_prefix = max(prefixes, key=lambda pr: PREFIX_PRIORITY.get(pr, 0))
    if best_prefix not in VALID_PREFIXES:
        cat_raw = anchor_hdr[1].strip().lower() if len(anchor_hdr) > 1 else ""
        cat_map = {
            "inverter": "INV",
            "meter": "MET",
            "sensor": "SEN",
            "battery": "BAT",
            "logger": "COM",
        }
        best_prefix = cat_map.get(cat_raw, "OTH")
    category = PREFIX_TO_CATEGORY[best_prefix]

    occupied: dict[tuple[str, int], int] = {}
    seen_tags: set[str] = set()
    merged_rows: list[list[str]] = []
    extra_merged = 0
    skipped_conflicts = 0

    for idx_file, (_, _fpath, _hdr, rows) in enumerate(parsed):
        for raw_row in rows:
            fc = raw_row[1].strip() if len(raw_row) > 1 else ""
            addr = raw_row[2].strip() if len(raw_row) > 2 else ""
            raw_dt = raw_row[3].strip() if len(raw_row) > 3 else ""
            norm_dt = Generator.normalize_type(raw_dt) or raw_dt.upper() or "U16"
            if fc not in ("1", "2", "3", "4") or not addr:
                continue
            masks = _occupied_bitmasks(fc, addr, norm_dt)
            if not masks or _bitmasks_overlap(occupied, masks):
                if idx_file > 0:
                    skipped_conflicts += 1
                continue
            norm = _normalize_row(raw_row, seen_tags)
            if norm is None:
                continue
            _merge_bitmasks(occupied, masks)
            merged_rows.append(norm)
            if idx_file > 0:
                extra_merged += 1

    if not merged_rows:
        return None

    # Sort deterministically by Function Code then integer base address
    def _sort_key(r: list[str]) -> tuple[int, int, str]:
        base = _parse_addr_int(r[2].split("_", 1)[0]) or 0
        return (int(r[1]), base, r[2])

    merged_rows.sort(key=_sort_key)
    for idx_row, r in enumerate(merged_rows, 1):
        r[0] = str(idx_row)

    target_base = f"{best_prefix}_{safe_dir_token(mfg)}_{safe_dir_token(rng)}_Generic"
    wpm_dir = range_dir / "WebdynSunPM"
    wsun_dir = range_dir / "WebdynSun"
    wpm_dir.mkdir(parents=True, exist_ok=True)
    wsun_dir.mkdir(parents=True, exist_ok=True)

    out_csv = wpm_dir / f"{target_base}.csv"
    header_row = [
        "Modbus",
        category,
        Generator.sanitize_csv_field(mfg),
        Generator.sanitize_csv_field(f"{rng} Generic"),
    ] + [""] * 7
    with staged_text_output(str(out_csv), encoding="utf-8") as fp:
        writer = csv.writer(fp, delimiter=";", lineterminator="\r\n")
        writer.writerow(header_row)
        writer.writerows(merged_rows)

    out_ini: Path | None = None
    if generate_ini:
        out_ini = wsun_dir / f"{target_base}.ini"
        convert_sunpm_csv_to_webdynsun_ini(out_csv, out_ini)
        for old_ini in list(wsun_dir.glob("*.ini")):
            if old_ini.resolve() != out_ini.resolve() and not old_ini.name.startswith("REF_"):
                try:
                    if not old_ini.is_symlink():
                        os.chmod(old_ini, stat.S_IWRITE)
                    old_ini.unlink()
                except OSError:
                    pass

    # Remove superseded CSVs inside WebdynSunPM/ only after both CSV and INI generation succeeded
    for old_csv in list(wpm_dir.glob("*.csv")):
        if old_csv.resolve() != out_csv.resolve():
            try:
                if not old_csv.is_symlink():
                    os.chmod(old_csv, stat.S_IWRITE)
                old_csv.unlink()
            except OSError:
                pass

    return ConsolidatedRangeResult(
        manufacturer=mfg,
        range_name=rng,
        output_csv=out_csv,
        output_ini=out_ini,
        source_count=len(csv_paths),
        register_count=len(merged_rows),
        merged_extra_rows=extra_merged,
        skipped_conflicts=skipped_conflicts,
    )


def _body_digest(csv_path: Path) -> str:
    _, rows = _read_csv_rows(csv_path)
    normalized = "|".join(
        ";".join(
            (
                r[1].strip(),
                r[2].strip(),
                r[3].strip().upper(),
                r[7].strip(),
                r[8].strip(),
                r[10].strip(),
            )
        )
        for r in rows
        if len(r) >= 11
    )
    return hashlib.sha256(normalized.encode("utf-8")).hexdigest()


PROTECTED_INTENTIONAL_RANGES: dict[str, frozenset[str]] = {
    "FoxESS": frozenset(
        {
            "P3_Pro",
            "H3_Pro",
            "P3_H3_Pro",
            "P3",
            "H3_Smart",
            "P3_H3_Smart_Common",
            "H3",
        }
    ),
}


def is_legacy_range(range_dir: Path) -> bool:
    """Identify a standalone catalog range that preserves an earlier release."""
    return range_dir.name.casefold().startswith(LEGACY_RANGE_PREFIX.casefold())


def _is_legacy_range_csv(csv_path: Path) -> bool:
    return csv_path.parent.name == "WebdynSunPM" and is_legacy_range(csv_path.parent.parent)


def collapse_exact_duplicate_ranges(root_dir: Path) -> int:
    """Remove cross-range exact-body duplicates under the same manufacturer."""
    if not root_dir.is_dir():
        return 0
    removed = 0
    for mfg_dir in sorted(d for d in root_dir.iterdir() if d.is_dir()):
        protected = PROTECTED_INTENTIONAL_RANGES.get(mfg_dir.name, frozenset())
        by_digest: dict[str, list[Path]] = defaultdict(list)
        for rng_dir in sorted(d for d in mfg_dir.iterdir() if d.is_dir()):
            if is_legacy_range(rng_dir) or rng_dir.name in protected:
                continue
            csvs = list((rng_dir / "WebdynSunPM").glob("*.csv"))
            if len(csvs) != 1:
                continue
            by_digest[_body_digest(csvs[0])].append(rng_dir)

        for _digest, dirs in by_digest.items():
            if len(dirs) <= 1:
                continue
            dirs.sort(key=lambda d: (0 if "Generic" in d.name else 1, len(d.name), d.name))
            for dup_dir in dirs[1:]:
                if _rmtree_safe(dup_dir):
                    removed += 1
    return removed


def consolidate_directory(
    root_dir: Path,
    *,
    generate_ini: bool = True,
    dedup_cross_range: bool = True,
) -> dict[str, int]:
    """Consolidate catalog ranges and preserve standalone legacy model profiles."""
    stats = {
        "input_csvs": 0,
        "ranges": 0,
        "output_csvs": 0,
        "ini_valid": 0,
        "cross_range_removed": 0,
    }
    if not root_dir.exists():
        return stats

    all_csvs = iter_definition_csvs(root_dir)
    stats["input_csvs"] = len(all_csvs)

    def inside_legacy_range(path: Path) -> bool:
        relative = path.relative_to(root_dir)
        return (
            len(relative.parts) > 2 or (len(relative.parts) == 2 and path.is_dir())
        ) and is_legacy_range(Path(relative.parts[1]))

    buckets: dict[tuple[str, str], list[Path]] = defaultdict(list)
    legacy_ranges: set[Path] = set()
    for csv_path in all_csvs:
        if inside_legacy_range(csv_path) and not _is_legacy_range_csv(csv_path):
            continue
        if _is_legacy_range_csv(csv_path):
            range_dir = csv_path.parent.parent
            legacy_ranges.add(range_dir)
            stats["output_csvs"] += 1
            if generate_ini:
                ini_path = range_dir / "WebdynSun" / csv_path.with_suffix(".ini").name
                if ini_path.is_file() and verify_webdynsun_ini(ini_path)[0]:
                    stats["ini_valid"] += 1
            continue
        hdr, _ = _read_csv_rows(csv_path)
        hdr_mfg = hdr[2] if len(hdr) > 2 else ""
        hdr_model = hdr[3] if len(hdr) > 3 else ""
        parts = csv_path.stem.split("_")
        raw_mfg = (
            parts[1]
            if (len(parts) > 1 and parts[0].upper() in (*VALID_PREFIXES, "WPM"))
            else parts[0]
        )
        mfg = canonical_manufacturer(raw_mfg, hdr_mfg, csv_path.name)
        rng = canonical_range(mfg, csv_path.name, hdr_model)

        dest_dir = root_dir / mfg / rng / "WebdynSunPM"
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest_csv = dest_dir / csv_path.name
        if csv_path.resolve() != dest_csv.resolve():
            if dest_csv.exists():
                # Keep colliding input CSV under a unique staging name so its registers are merged
                for suffix_idx in range(2, 10_000):
                    alt_dest = dest_dir / f"{csv_path.stem}__merge{suffix_idx}{csv_path.suffix}"
                    if not alt_dest.exists():
                        dest_csv = alt_dest
                        break
                else:
                    raise RuntimeError(
                        f"Exceeded merge collision suffix limit for {dest_dir / csv_path.name}"
                    )
            try:
                shutil.move(str(csv_path), str(dest_csv))
            except OSError:
                if not dest_csv.exists():
                    shutil.copy2(str(csv_path), str(dest_csv))
        buckets[(mfg, rng)].append(dest_csv)

    stats["ranges"] = len(legacy_ranges)

    from DefFileGenerator.versioning import sync_versioning_for_range

    for (mfg, rng), files in sorted(buckets.items()):
        range_dir = root_dir / mfg / rng
        res = consolidate_range_csvs(files, range_dir, mfg, rng, generate_ini=generate_ini)
        if res is None:
            continue
        stats["ranges"] += 1
        stats["output_csvs"] += 1
        if res.output_ini is not None:
            ok_ini, _ = verify_webdynsun_ini(res.output_ini)
            if ok_ini:
                stats["ini_valid"] += 1
        sync_versioning_for_range(range_dir, update_readme=False)

    # Defer destructive cleanup until range consolidation succeeds
    ini_candidates: list[Path] = []
    for dirpath, dirnames, filenames in os.walk(root_dir):
        dirnames[:] = sorted(d for d in dirnames if d != "sources")
        for fn in sorted(filenames):
            if fn.lower().endswith(".ini"):
                ini_candidates.append(Path(dirpath) / fn)
    for ini_old in ini_candidates:
        if inside_legacy_range(ini_old):
            continue
        if ini_old.parent.name != "WebdynSun":
            try:
                if not ini_old.is_symlink():
                    os.chmod(ini_old, stat.S_IWRITE)
                ini_old.unlink()
            except OSError:
                pass
        else:
            # Remove stale .ini if corresponding WebdynSunPM/*.csv is missing
            wpm_dir = ini_old.parent.parent / "WebdynSunPM"
            if not ini_old.name.startswith("REF_") and not (
                wpm_dir.is_dir() and (wpm_dir / ini_old.with_suffix(".csv").name).is_file()
            ):
                try:
                    if not ini_old.is_symlink():
                        os.chmod(ini_old, stat.S_IWRITE)
                    ini_old.unlink()
                except OSError:
                    pass

    # Remove orphaned range directories lacking WebdynSunPM/*.csv (skip symlinks and preserve sources/)
    for mfg_dir in sorted(d for d in root_dir.iterdir() if d.is_dir() and not d.is_symlink()):
        for rng_dir in sorted(d for d in mfg_dir.iterdir() if d.is_dir() and not d.is_symlink()):
            if is_legacy_range(rng_dir):
                continue
            wpm_dir = rng_dir / "WebdynSunPM"
            src_dir = rng_dir / "sources"
            has_real_sources = src_dir.is_dir() and any(
                p.is_file() and p.name != "README.md" for p in src_dir.iterdir()
            )
            if (not wpm_dir.is_dir() or not any(wpm_dir.glob("*.csv"))) and not has_real_sources:
                _rmtree_safe(rng_dir)
        if not any(mfg_dir.iterdir()):
            mfg_dir.rmdir()

    dir_candidates: list[Path] = []
    for dirpath, dirnames, _ in os.walk(root_dir):
        dirnames[:] = sorted(d for d in dirnames if d != "sources")
        for dname in dirnames:
            cand = Path(dirpath) / dname
            if not cand.is_symlink():
                dir_candidates.append(cand)
    for d in sorted(dir_candidates, reverse=True):
        if inside_legacy_range(d):
            continue
        try:
            if not any(d.iterdir()):
                d.rmdir()
        except OSError:
            pass

    if dedup_cross_range:
        stats["cross_range_removed"] = collapse_exact_duplicate_ranges(root_dir)
        if stats["cross_range_removed"]:
            remaining = iter_definition_csvs(root_dir)
            stats["output_csvs"] = len(remaining)

    return stats


def _extract_model_tokens(name: str, mfg_lower: str) -> set[str]:
    """Extract normalized alphanumeric tokens from a CSV filename or folder name."""
    stem = Path(name).stem.lower()
    raw_tokens = [t for t in re.split(r"[^a-z0-9]+", stem) if t]
    skip = {
        "inv",
        "bat",
        "met",
        "sen",
        "com",
        "oth",
        "generic",
        "modbus",
        "rtu",
        "tcp",
        "csv",
        "series",
        mfg_lower,
        "ginlong",
    }
    return {t for t in raw_tokens if t not in skip and len(t) >= 2}


def resolve_consolidated_source(
    repo_root: Path,
    filename: str,
    network_path: Path | None = None,
    preferred_subdirs: tuple[str, ...] = (
        "production",
        "tagged_definitions",
        "Definitions",
        "generated_definitions",
    ),
) -> Path | None:
    """Resolve a legacy or Generic definition filename inside a consolidated catalog tree.

    Checks fast O(1) paths across *preferred_subdirs* (`<sub_dir>/<filename>`,
    `<sub_dir>/<Mfg>/<filename>`, `<sub_dir>/<Mfg>/<Range>/WebdynSunPM/*.csv`),
    then fuzzy token matches under the canonical manufacturer directory before *network_path*.
    Standalone legacy model profiles are published assets and are excluded from generation inputs.
    """
    if not filename or "/" in filename or "\\" in filename:
        return None
    raw_path = Path(filename)
    if raw_path.is_absolute() or raw_path.anchor or ".." in raw_path.parts:
        return None
    safe_name = raw_path.name
    if not safe_name or safe_name in (".", ".."):
        return None
    parts = Path(safe_name).stem.split("_")
    req_prefix = (
        parts[0] if parts and parts[0] in {"INV", "BAT", "MET", "SEN", "COM", "OTH"} else ""
    )
    raw_mfg = parts[1] if len(parts) > 1 else ""
    mfg_candidates: list[str] = []
    for candidate in (canonical_manufacturer(raw_mfg, filename=safe_name), raw_mfg):
        if (
            candidate
            and candidate not in (".", "..")
            and "/" not in candidate
            and "\\" not in candidate
            and candidate not in mfg_candidates
        ):
            mfg_candidates.append(candidate)
    if raw_mfg.lower() == "ginlong" and "Solis" not in mfg_candidates:
        mfg_candidates.insert(0, "Solis")

    mfg_indexes: dict[Path, DefinitionIndex] = {}

    def _get_mfg_index(mfg_dir: Path) -> DefinitionIndex:
        idx = mfg_indexes.get(mfg_dir)
        if idx is None:
            idx = DefinitionIndex(mfg_dir)
            mfg_indexes[mfg_dir] = idx
        return idx

    for sub in preferred_subdirs:
        root = repo_root / sub
        if not root.is_dir():
            continue
        root_resolved = root.resolve()
        direct = root / safe_name
        if direct.is_file() and direct.resolve().is_relative_to(root_resolved):
            return direct
        for mfg in mfg_candidates:
            mfg_dir = root / mfg
            if not mfg_dir.is_dir() or not mfg_dir.resolve().is_relative_to(root_resolved):
                continue
            exact_hits = [
                p
                for p in _get_mfg_index(mfg_dir).iter_csvs(safe_name)
                if p.name == safe_name and not _is_legacy_range_csv(p)
            ]
            if exact_hits:
                return exact_hits[0]
            rng = canonical_range(mfg, safe_name)
            wpm_dir = mfg_dir / rng / "WebdynSunPM"
            if (
                wpm_dir.is_dir()
                and wpm_dir.resolve().is_relative_to(root_resolved)
                and not is_legacy_range(wpm_dir.parent)
            ):
                cands = sorted(wpm_dir.glob("*.csv"))
                if cands:
                    if req_prefix:
                        pref_hit = next(
                            (c for c in cands if c.name.startswith(f"{req_prefix}_")), None
                        )
                        if pref_hit is not None:
                            return pref_hit
                    return cands[0]

    target_tokens = _extract_model_tokens(
        safe_name, (mfg_candidates[0] if mfg_candidates else "").lower()
    )
    best_score = 0
    best_path: Path | None = None
    for sub in preferred_subdirs:
        sub_dir = repo_root / sub
        if not sub_dir.is_dir():
            continue
        sub_resolved = sub_dir.resolve()
        for mfg in mfg_candidates:
            mfg_dir = sub_dir / mfg
            if not mfg_dir.is_dir() or not mfg_dir.resolve().is_relative_to(sub_resolved):
                continue
            for csv_path in _get_mfg_index(mfg_dir).iter_csvs():
                if _is_legacy_range_csv(csv_path):
                    continue
                cand_tokens = _extract_model_tokens(
                    f"{csv_path.parent.parent.name}_{csv_path.stem}", mfg.lower()
                )
                overlap = len(target_tokens & cand_tokens)
                if overlap == 0:
                    continue
                score = overlap * 10
                if req_prefix and csv_path.name.startswith(f"{req_prefix}_"):
                    score += 5
                if cand_tokens == target_tokens:
                    score += 20
                if score > best_score:
                    best_score = score
                    best_path = csv_path
        if best_path is not None:
            return best_path

    if network_path is not None and network_path.exists():
        return network_path
    return None


__all__ = [
    "ConsolidatedRangeResult",
    "canonical_manufacturer",
    "canonical_range",
    "collapse_exact_duplicate_ranges",
    "consolidate_directory",
    "consolidate_range_csvs",
    "resolve_consolidated_source",
    "safe_dir_token",
]
