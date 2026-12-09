#!/usr/bin/env python3
"""
FoxESS Complete Dual-Target Definitions Engine.

Generates certified WebdynSunPM (.csv) and WebdynSun Classic (.ini) Generic
definitions for ALL FoxESS inverter, battery, meter, and sensor ranges using:
  1. Official FoxESS Modbus Protocol PDFs in `sources/FoxESS/`.
  2. Verified `nathanmarlor/foxess_modbus` MIT register reference JSON in
     `sources/FoxESS/foxess_modbus_upstream_reference.json`.
"""

from __future__ import annotations

import csv
import hashlib
import json
import math
import re
from pathlib import Path
from typing import Any

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import staged_text_output
from DefFileGenerator.knowledge_miner import infer_sunpm_tag
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.project_layout import find_manufacturer_range, iter_manufacturer_ranges
from DefFileGenerator.range_consolidator import _occupied_slots, is_legacy_range
from DefFileGenerator.versioning import update_range_versions
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini

REPO_ROOT = Path(__file__).resolve().parents[2]
FOXESS_MANUALS_DIR = REPO_ROOT / "sources" / "FoxESS"
UPSTREAM_REF_JSON = FOXESS_MANUALS_DIR / "foxess_modbus_upstream_reference.json"

# FoxESS series mapping to verified upstream profile keys (deduplicated & consolidated)
UPSTREAM_RANGE_SPECS: dict[str, dict[str, Any]] = {
    "H1_G1_AC1": {
        "profiles": ["H1_G1", "H1_LAN", "H1_US"],
        "prefix": "INV",
        "category": "Inverter",
        "model": "H1_G1 / AC1 / AIO-H1 / H1_US Generic",
        "sources": ["foxess_modbus_upstream_reference.json", "LICENSE_foxess_modbus_MIT.txt"],
    },
    "H1_G2_P1": {
        "profiles": ["H1_G2"],
        "prefix": "INV",
        "category": "Inverter",
        "model": "H1_G2_P1 Generic",
        "sources": [
            "foxess_modbus_upstream_reference.json",
            "FoxESS_Modbus_Protocol_V1.05.04.00.pdf",
            "LICENSE_foxess_modbus_MIT.txt",
        ],
    },
    "H3": {
        "profiles": ["H3"],
        "prefix": "INV",
        "category": "Inverter",
        "model": "H3 Generic",
        "sources": [
            "foxess_modbus_upstream_reference.json",
            "FoxESS_Modbus_Protocol_V1.05.04.00.pdf",
            "LICENSE_foxess_modbus_MIT.txt",
        ],
    },
    "P3_H3_Smart_Common": {
        "profiles": ["H3_SMART", "EVO", "KH"],
        "prefix": "INV",
        "category": "Inverter",
        "model": "P3 / H3 Smart / EVO / KH Generic",
        "sources": [
            "foxess_modbus_upstream_reference.json",
            "FoxESS-P3-5.0-SH-P3-15.0-SH-Oswiadczenie.pdf",
            "FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf",
            "LICENSE_foxess_modbus_MIT.txt",
        ],
    },
}

# Canonical non-redundant FoxESS production ranges.
CANONICAL_FOXESS_RANGES: tuple[str, ...] = (
    "H1_G1_AC1",
    "H1_G2_P1",
    "H3",
    "P3_H3_Smart_Common",
    "P3_H3_Pro",
    "R_Series",
    "R_V_H3plus_GmaxPlus",
    "Battery_HV_ECS_EP_Mira",
    "G_MAX",
)


def _normalize_foxess_unit(raw: str) -> str:
    """Normalizes units and strips leading quote CSV-injection artifacts."""
    u = raw.replace("\x92", "'").replace("\u2019", "'").strip()
    if u.startswith("'") and len(u) > 1:
        u = u[1:].strip()
    if u in ("", "-", "N/A", "n/a"):
        return ""
    if u in ("C", "℃", "°c", "degC"):
        return "°C"
    if u.lower() == "pct":
        return "%"
    if u in ("VAr", "VAR"):
        return "Var"
    return Generator.sanitize_csv_field(u)


def _format_coef(raw: Any, default: float = 1.0) -> str:
    """Format scale/offset coefficient deterministically to 6 decimals."""
    try:
        val = float(raw)
        if not math.isfinite(val):
            val = default
    except (TypeError, ValueError):
        val = default
    return f"{val:.6f}"


def validate_foxess_catalog(production_root: Path) -> list[str]:
    """Return deterministic layout errors for the canonical FoxESS catalog.

    This validator is deliberately read-only so it can run in CI before any
    generator writes outputs, and rejects Legacy_* or extra uncatalogued ranges.
    """
    fox_root = production_root / "FoxESS"
    errors: list[str] = []
    if not fox_root.is_dir():
        return [f"missing FoxESS root: {fox_root}"]
    actual: dict[str, Path] = {}
    for path in iter_manufacturer_ranges(fox_root):
        name = path.name
        if name in actual:
            errors.append(f"duplicate equipment range: {name}")
        actual[name] = path
        if is_legacy_range(path):
            errors.append(f"prohibited Legacy range present: {name}")
        elif name not in CANONICAL_FOXESS_RANGES:
            errors.append(f"unexpected non-canonical range: {name}")
    for range_name in CANONICAL_FOXESS_RANGES:
        range_dir = actual.get(range_name)
        if range_dir is None:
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
            errors.extend(_validate_foxess_csv(range_name, csvs[0]))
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


def _validate_foxess_csv(range_name: str, csv_path: Path) -> list[str]:
    """Validate the register-level contract before accepting a FoxESS map."""
    errors: list[str] = []
    try:
        rows = list(csv.reader(csv_path.open(encoding="utf-8-sig", newline=""), delimiter=";"))
    except (OSError, UnicodeError) as exc:
        return [f"{range_name}: cannot read CSV ({exc})"]
    if not rows or len(rows[0]) != 11:
        errors.append(f"{range_name}: CSV header must contain 11 fields")
        return errors
    occupied_words: set[tuple[str, str]] = set()
    occupied_bits: set[tuple[str, str, str]] = set()
    allowed_fc = {"2", "3", "4"}
    for row_number, row in enumerate(rows[1:], 1):
        if len(row) != 11:
            errors.append(f"{range_name}: row {row_number} has {len(row)} fields")
            continue
        if row[0] != str(row_number):
            errors.append(
                f"{range_name}: row index {row[0]!r} is not sequential at row {row_number}"
            )
        if row[1] not in allowed_fc:
            errors.append(
                f"{range_name}: row {row_number} uses unsupported function code {row[1]!r}"
            )
        if row[5].strip().lower() == "reserve":
            errors.append(f"{range_name}: row {row_number} contains placeholder 'reserve' entry")
        if any(
            (0x00 <= ord(c) < 0x20 and c != "\t") or (0x80 <= ord(c) <= 0x9F)
            for f in row
            for c in f
        ):
            errors.append(f"{range_name}: row {row_number} contains unsafe control character")
        if row[9].startswith("'"):
            errors.append(f"{range_name}: row {row_number} unit starts with quote {row[9]!r}")
        if row[6].strip().startswith("CMD_") and row[10].strip() not in ("0", "1"):
            errors.append(
                f"{range_name}: row {row_number} CMD_ tag {row[6]!r} has non-write action {row[10]!r}"
            )
        try:
            address = int(row[2].split("_", 1)[0])
            if not 0 <= address <= 65535:
                errors.append(f"{range_name}: row {row_number} address out of range")
            slots = _occupied_slots(row[1], row[2], row[3])
            if not slots:
                errors.append(f"{range_name}: row {row_number} has no occupied register slots")
            else:
                addr_parts = row[2].strip().split("_")
                is_subword_bit_slice = (
                    row[3].strip().upper() == "BITS"
                    and len(addr_parts) == 3
                    and addr_parts[1].isdigit()
                    and addr_parts[2].isdigit()
                    and int(addr_parts[2]) < 16
                )
                if is_subword_bit_slice:
                    bit_keys = {(slot[1], slot[2], slot[3]) for slot in slots if len(slot) >= 4}
                    if bit_keys & occupied_bits:
                        errors.append(
                            f"{range_name}: row {row_number} overlaps a previous register"
                        )
                    occupied_bits.update(bit_keys)
                else:
                    word_keys = {(slot[1], slot[2]) for slot in slots if len(slot) >= 3}
                    if word_keys & occupied_words:
                        errors.append(
                            f"{range_name}: row {row_number} overlaps a previous register"
                        )
                    occupied_words.update(word_keys)
        except (TypeError, ValueError, KeyError) as exc:
            errors.append(
                f"{range_name}: row {row_number} has invalid register coordinates ({exc})"
            )
        try:
            scale = float(row[7])
            if not math.isfinite(scale) or scale == 0:
                errors.append(f"{range_name}: row {row_number} has invalid scale {row[7]!r}")
        except ValueError:
            errors.append(f"{range_name}: row {row_number} has invalid scale {row[7]!r}")
    return errors


def _rows_to_csv_text(
    category: str,
    model_name: str,
    rows: list[list[str]],
) -> str:
    header = ";".join(
        ["Modbus", category, "FoxESS", Generator.sanitize_csv_field(model_name)] + [""] * 7
    )
    lines = [header]
    for idx, r in enumerate(rows, 1):
        row = list(r)
        row[0] = str(idx)
        lines.append(";".join(row))
    return "\r\n".join(lines) + "\r\n"


def _build_rows_from_upstream(
    profile_keys: list[str],
    ref_data: dict[str, list[dict[str, Any]]],
    equipment_type: str,
    filter_fn: Any = None,
) -> list[list[str]]:
    occupied: set[tuple[str, ...]] = set()
    seen_tags: set[str] = set()
    rows: list[list[str]] = []

    for pk in profile_keys:
        for rec in ref_data.get(pk, []):
            if filter_fn is not None and not filter_fn(rec):
                continue
            fc = str(rec["fc"])
            addr = str(rec["addr"])
            dtype = str(rec.get("type", "U16")).upper()
            raw_name = str(rec.get("name", "")).strip() or f"Reg_{addr}"
            if "reserve" in raw_name.lower():
                continue
            slots = _occupied_slots(fc, addr, dtype)
            if not slots or (slots & occupied):
                continue

            name = _clean_foxess_pdf_name(raw_name)
            scale = float(rec.get("scale", 1.0) or 1.0)
            unit = _normalize_foxess_unit(str(rec.get("unit", "")))
            if "temp" in name.lower() and not unit and "status" not in name.lower():
                unit = "°C"
            writable = bool(rec.get("writable", False))
            if fc == "3" and writable:
                action = "1"
            elif any(
                k in name.lower()
                for k in ("fault", "alarm", "error", "warning", "lost", "abnormality")
            ):
                action = "9"
            elif any(k in name.lower() for k in ("version", "serial", "model", "status", "state")):
                action = "2"
            else:
                action = "4"

            base_addr = addr.split("_", 1)[0]
            if fc == "3" and base_addr == "46501":
                tag = "CMD_P_AC_SET_ABS"
            elif fc == "3" and base_addr == "46616":
                tag = "CMD_P_AC_LIM_ABS"
            else:
                tag = infer_sunpm_tag(name, equipment_type=equipment_type)
            if tag:
                if tag in seen_tags:
                    tag = ""
                else:
                    seen_tags.add(tag)

            occupied.update(slots)
            rows.append(
                [
                    "0",
                    fc,
                    addr,
                    dtype,
                    "",
                    name,
                    Generator.sanitize_csv_field(tag),
                    f"{scale:.6f}",
                    "0.000000",
                    unit,
                    action,
                ]
            )

    rows.sort(key=lambda r: (int(r[1]), int(r[2].split("_", 1)[0])))
    return rows


def _extract_v10505_tables(pdf_path: Path) -> list[tuple[int, str, str, str, str, int, str]]:
    """Extract (addr, rw, dtype, unit, gain, words, name) rows from FoxESS V1.05.05.00 PDF."""
    import pdfplumber

    out: list[tuple[int, str, str, str, str, int, str]] = []
    if not pdf_path.is_file():
        return out

    with pdfplumber.open(pdf_path) as doc:
        for page in doc.pages:
            for tbl in page.extract_tables() or []:
                for raw in tbl:
                    cells = [re.sub(r"\s+", " ", (c or "")).strip() for c in raw]
                    if len(cells) < 8 or cells[2] not in ("RO", "RW", "WO"):
                        continue
                    name, rw, dt, unit, gain, addr_s, cnt_s = (
                        cells[1],
                        cells[2],
                        cells[3],
                        cells[4],
                        cells[5],
                        cells[6],
                        cells[7],
                    )
                    if not addr_s.isdigit():
                        continue
                    words = int(cnt_s) if cnt_s.isdigit() and int(cnt_s) > 0 else 1
                    out.append((int(addr_s), rw, dt, unit, gain, words, name))
    return out


def _clean_foxess_pdf_name(raw_name: str) -> str:
    """Normalize PDF line-break and Windows-1252 artifacts in FoxESS register names."""
    s = raw_name.replace("\x92", "'").replace("\u2019", "'")
    s = re.sub(r"Temperatur\s+e", "Temperature", s)
    s = re.sub(r"shut-\s*dowm", "shut-down", s, flags=re.I)
    s = re.sub(r"ChrInLowIm\s+port", "ChrInLowImport", s)
    s = re.sub(r"ChrInLowTi\s+me", "ChrInLowTime", s)
    return Generator.sanitize_csv_field(re.sub(r"\s+", " ", s).strip())


def _pdf_rows_to_webdyn_rows(
    records: list[tuple[int, str, str, str, str, int, str]],
    equipment_type: str,
) -> list[list[str]]:
    occupied: set[tuple[str, ...]] = set()
    seen_tags: set[str] = set()
    rows: list[list[str]] = []

    dt_map = {
        "U16": "U16",
        "I16": "I16",
        "U32": "U32",
        "I32": "I32",
        "STR": "STRING",
        "BITFIELD 16": "U16",
        "BITFIELD16": "U16",
        "BITFIELD 32": "U32",
        "BITFIELD32": "U32",
    }

    for addr, rw, raw_dt, raw_unit, gain, words, raw_name in records:
        dtype = dt_map.get(raw_dt.upper(), "U16")
        if dtype == "U16" and words == 2:
            dtype = "U32"
        elif dtype == "I16" and words == 2:
            dtype = "I32"

        addr_str = f"{addr}_{words * 2}" if dtype == "STRING" else str(addr)
        fc = "3"
        slots = _occupied_slots(fc, addr_str, dtype)
        if not slots or (slots & occupied):
            continue

        coef_a = 1.0
        if gain and gain.upper() not in ("N/A", "-"):
            try:
                gval = float(gain)
                if gval != 0:
                    coef_a = 1.0 / gval
            except ValueError:
                coef_a = 1.0

        unit = "" if raw_unit.upper() in ("", "N/A", "-") else _normalize_foxess_unit(raw_unit)
        name = _clean_foxess_pdf_name(raw_name)
        if (
            "temperature" in name.lower()
            and not unit
            and not any(k in name.lower() for k in ("status", "range", "byte"))
        ):
            unit = "°C"

        if rw in ("RW", "WO", "W"):
            action = "1"
        elif any(
            k in name.lower() for k in ("fault", "alarm", "error", "warning", "lost", "abnormality")
        ):
            action = "9"
        elif dtype == "STRING" or any(
            k in name.lower() for k in ("version", "type", "status", "sn")
        ):
            action = "2"
        else:
            action = "4"

        tag = infer_sunpm_tag(name, equipment_type=equipment_type)
        if tag:
            if tag in seen_tags:
                tag = ""
            else:
                seen_tags.add(tag)

        occupied.update(slots)
        rows.append(
            [
                "0",
                fc,
                addr_str,
                dtype,
                "",
                name,
                Generator.sanitize_csv_field(tag),
                f"{coef_a:.6f}",
                "0.000000",
                unit,
                action,
            ]
        )

    rows.sort(key=lambda r: (int(r[1]), int(r[2].split("_", 1)[0])))
    return rows


def _find_range_csv(target_roots: list[Path], range_name: str, filename: str) -> Path | None:
    for root in target_roots:
        range_dir = find_manufacturer_range(root / "FoxESS", range_name)
        if range_dir is not None:
            candidate = range_dir / "WebdynSunPM" / filename
            if candidate.is_file():
                return candidate
    return None


def _sanitize_p3_h3_pro_rows(
    pro_src: Path, pdf_tables: list[tuple[int, str, str, str, str, int, str]]
) -> list[list[str]]:
    with open(pro_src, encoding="utf-8-sig", newline="") as fp:
        pro_rows = list(csv.reader(fp, delimiter=";"))[1:]
    if not pro_rows:
        return []
    bits_addrs = {r[2].split("_")[0] for r in pro_rows if r[3] == "BITS"}
    pro_rows = [r for r in pro_rows if not (r[3] != "BITS" and r[2].split("_")[0] in bits_addrs)]
    occ_p: set[tuple[str, ...]] = set()
    seen_p_tags: set[str] = set()
    existing_base_addrs: set[str] = set()
    for r in pro_rows:
        r[5] = _clean_foxess_pdf_name(r[5])
        r[7] = _format_coef(r[7], 1.0)
        r[8] = _format_coef(r[8], 0.0)
        r[9] = _normalize_foxess_unit(r[9])
        occ_p.update(_occupied_slots(r[1], r[2], r[3]))
        existing_base_addrs.add(r[2].split("_")[0])
        if r[6].strip():
            seen_p_tags.add(r[6].strip())
    pdf_all_recs = [r for r in pdf_tables if r[6].strip() and "reserve" not in r[6].lower()]
    for cr in _pdf_rows_to_webdyn_rows(pdf_all_recs, "Inverter"):
        base_a = cr[2].split("_")[0]
        sl = _occupied_slots(cr[1], cr[2], cr[3])
        if base_a not in existing_base_addrs and sl and not (sl & occ_p):
            occ_p.update(sl)
            existing_base_addrs.add(base_a)
            if cr[6] and cr[6] in seen_p_tags:
                cr[6] = ""
            elif cr[6]:
                seen_p_tags.add(cr[6])
            pro_rows.append(cr)
    pro_rows.sort(key=lambda r: (int(r[1]), int(r[2].split("_", 1)[0])))
    return pro_rows


def _sanitize_r_series_rows(r_src: Path) -> list[list[str]]:
    with open(r_src, encoding="utf-8-sig", newline="") as fp:
        raw_rows = list(csv.reader(fp, delimiter=";"))[1:]
    temp_unit_addrs = {"37611", "37617", "37618", "38309", "38315", "38316", "39141"}
    out: list[list[str]] = []
    for r in raw_rows:
        row = list(r)
        if row[5].strip().lower() == "reserve":
            continue
        row[5] = _clean_foxess_pdf_name(row[5])
        row[7] = _format_coef(row[7], 1.0)
        row[8] = _format_coef(row[8], 0.0)
        row[9] = _normalize_foxess_unit(row[9])
        base = row[2].split("_")[0]
        if base in temp_unit_addrs and not row[9]:
            row[9] = "°C"
        # Normalize Model 701 VA/Var/PF and fix 0.11 -> 0.10 scaling typo on Model 704 (40300)
        if base == "40079":
            row[7] = "0.100000"
            row[9] = "kVA"
        elif base == "40080":
            row[7] = "0.100000"
            row[9] = "kvar"
        elif base == "40081":
            row[9] = ""
        elif base == "40300":
            row[7] = "0.100000"
            row[9] = "%"
            row[10] = "1"
        elif base == "40301":
            row[6] = row[6] or "CMD_Q_ENA"
            row[10] = "1"
        elif base == "40302":
            row[10] = "1"
        elif base == "43142":
            row[5] = "Power Limit Of Feed Grid (85=Ext 40300 Ctrl, 170=Meter 0-Inj)"
        elif base == "43144":
            row[9] = "%"
            row[10] = "1"
        out.append(row)
    out.sort(key=lambda r: (int(r[1]), int(r[2].split("_", 1)[0])))
    return out


def _sanitize_gmax_rows(g_src: Path) -> list[list[str]]:
    with open(g_src, encoding="utf-8-sig", newline="") as fp:
        raw_rows = list(csv.reader(fp, delimiter=";"))[1:]
    out: list[list[str]] = []
    for r in raw_rows:
        row = list(r)
        if "reserve" in row[5].lower():
            continue
        row[5] = _clean_foxess_pdf_name(row[5])
        row[7] = _format_coef(row[7], 1.0)
        row[8] = _format_coef(row[8], 0.0)
        row[9] = _normalize_foxess_unit(row[9])
        fc = row[1].strip()
        base = row[2].split("_")[0]
        if base == "763":
            row[9] = "kW"
            if row[6].strip() == "CMD_ON":
                row[6] = ""
        # Enforce Modbus R/W discipline: FC4 Input Registers are read-only; FC3 controls are writable
        if fc == "4" and row[10].strip() == "1":
            row[10] = "4"
        elif fc == "3" and base in {"763", "2000", "60120", "60121"}:
            row[10] = "1"
        out.append(row)
    out.sort(key=lambda r: (int(r[1]), int(r[2].split("_", 1)[0])))
    return out


def _upgrade_rv_h3plus_gmaxplus_rows(rv_src: Path) -> list[list[str]]:
    """Sanitize Model 701 scaling/tags and add verified Model 704 + ExportLimit controls."""
    with open(rv_src, encoding="utf-8-sig", newline="") as fp:
        raw_rows = list(csv.reader(fp, delimiter=";"))[1:]

    # Official RVH3plus V1.07 (p.8) scale factors and canonical tags for Model 701
    m701_fixes: dict[str, tuple[str, str, str, str]] = {
        "40078": ("P_AC", "100.000000", "W", "4"),
        "40079": ("S_AC", "100.000000", "VA", "4"),
        "40080": ("Q_AC", "100.000000", "Var", "4"),
        "40081": ("PF", "0.001000", "", "4"),
        "40082": ("FREQ", "0.010000", "Hz", "4"),
        "40084": ("E_TOT", "100.000000", "Wh", "4"),
        "40088": ("TEMP_INT", "0.100000", "°C", "4"),
        "40089": ("I_AC_1", "0.100000", "A", "4"),
        "40090": ("U_AC_L1L2", "0.100000", "V", "4"),
        "40091": ("U_AC_1", "0.100000", "V", "4"),
        "40092": ("I_AC_2", "0.100000", "A", "4"),
        "40093": ("U_AC_L2L3", "0.100000", "V", "4"),
        "40094": ("U_AC_2", "0.100000", "V", "4"),
        "40095": ("I_AC_3", "0.100000", "A", "4"),
        "40096": ("U_AC_L3L1", "0.100000", "V", "4"),
        "40097": ("U_AC_3", "0.100000", "V", "4"),
    }
    extra_tags: dict[str, str] = {
        "40984": "U_DC_MPPT_1",
        "40985": "I_DC_MPPT_1",
        "40986": "U_DC_MPPT_2",
        "40987": "I_DC_MPPT_2",
        "40988": "U_DC_MPPT_3",
        "40989": "I_DC_MPPT_3",
        "40990": "U_DC_MPPT_4",
        "40991": "I_DC_MPPT_4",
        "41897": "U_DC",
        "41898": "I_DC",
        "41899": "SOC",
        "41930": "SOH",
    }

    rows: list[list[str]] = []
    occupied: set[tuple[str, ...]] = set()
    used_tags: set[str] = set()
    for r in raw_rows:
        row = list(r)
        if row[5].strip().lower() == "reserve":
            continue
        row[5] = _clean_foxess_pdf_name(row[5])
        row[7] = _format_coef(row[7], 1.0)
        row[8] = _format_coef(row[8], 0.0)
        row[9] = _normalize_foxess_unit(row[9])
        base = row[2].split("_")[0]

        # Clear misassigned PF tag on SF_PF and mark Scale Factor registers read-only
        if 40098 <= int(base) <= 40106:
            row[6] = ""
            row[10] = "4"
        if base in m701_fixes:
            tag, coef, unit, act = m701_fixes[base]
            row[6], row[7], row[9], row[10] = tag, coef, unit, act
        elif base in extra_tags and not row[6].strip():
            row[6] = extra_tags[base]

        if row[6].strip():
            if row[6].strip() in used_tags:
                row[6] = ""
            else:
                used_tags.add(row[6].strip())

        sl = _occupied_slots(row[1], row[2], row[3])
        if sl and not (sl & occupied):
            occupied.update(sl)
            rows.append(row)

    # Field-tested Model 704 active/reactive control + 43142 feed-grid mode (0-based PDU)
    control_additions: list[list[str]] = [
        ["0", "3", "40298", "U16", "", "704_PFWInjEna", "", "1.000000", "0.000000", "", "1"],
        [
            "0",
            "3",
            "40299",
            "U16",
            "",
            "704_WMaxLimPctEna",
            "CMD_P_ENA",
            "1.000000",
            "0.000000",
            "",
            "1",
        ],
        [
            "0",
            "3",
            "40300",
            "U16",
            "",
            "704_WMaxLimPct (requires 43142=85)",
            "CMD_P_AC_SET_PERCENT",
            "0.100000",
            "0.000000",
            "%",
            "1",
        ],
        [
            "0",
            "3",
            "40301",
            "U16",
            "",
            "704_VarSetEna",
            "CMD_Q_ENA",
            "1.000000",
            "0.000000",
            "",
            "1",
        ],
        [
            "0",
            "3",
            "40302",
            "I32",
            "",
            "704_VarSet",
            "CMD_Q_AC_SET_PERCENT",
            "0.100000",
            "0.000000",
            "%",
            "1",
        ],
        ["0", "3", "40304", "I16", "", "704_PF_SF", "", "1.000000", "0.000000", "", "4"],
        ["0", "3", "40305", "I16", "", "704_WMaxLimPct_SF", "", "1.000000", "0.000000", "", "4"],
        ["0", "3", "40306", "I16", "", "704_VarSet_SF", "", "1.000000", "0.000000", "", "4"],
        ["0", "3", "40307", "U16", "", "704_PFWInj", "", "0.001000", "0.000000", "", "1"],
        ["0", "3", "40313", "U16", "", "704_LoadLimitPower", "", "0.100000", "0.000000", "kW", "1"],
        [
            "0",
            "3",
            "40314",
            "U16",
            "",
            "704_PVActivePowerSetpoint",
            "",
            "0.100000",
            "0.000000",
            "kW",
            "1",
        ],
        [
            "0",
            "3",
            "43142",
            "U16",
            "",
            "ExportLimit_PowerLimitOfFeedGrid (85=Ext 40300 Ctrl, 170=Meter 0-Inj)",
            "",
            "1.000000",
            "0.000000",
            "",
            "1",
        ],
        [
            "0",
            "3",
            "43143",
            "U16",
            "",
            "ExportLimit_PowerLimitMode",
            "",
            "1.000000",
            "0.000000",
            "",
            "1",
        ],
        [
            "0",
            "3",
            "43144",
            "U16",
            "",
            "ExportLimit_PowerLimitPercent",
            "",
            "0.100000",
            "0.000000",
            "%",
            "1",
        ],
    ]
    for cand in control_additions:
        sl = _occupied_slots(cand[1], cand[2], cand[3])
        if sl and not (sl & occupied):
            occupied.update(sl)
            if cand[6] and cand[6] in used_tags:
                cand[6] = ""
            elif cand[6]:
                used_tags.add(cand[6])
            rows.append(cand)

    rows.sort(key=lambda r: (int(r[1]), int(r[2].split("_", 1)[0])))
    return rows


def generate_all_foxess_ranges(target_roots: list[Path]) -> dict[str, Path]:
    """
    Generate all 9 canonical FoxESS Generic ranges (inverters and batteries) across
    target roots using verified PDF, XML/XLSX, and upstream references.
    Returns a map of `<range_name>` -> generated CSV path in the primary root.
    """
    ref_data: dict[str, list[dict[str, Any]]] = {}
    if UPSTREAM_REF_JSON.is_file():
        ref_data = json.loads(UPSTREAM_REF_JSON.read_text(encoding="utf-8"))

    v10505_pdf = FOXESS_MANUALS_DIR / "FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf"
    pdf_tables = _extract_v10505_tables(v10505_pdf)

    specs_to_emit: list[tuple[str, str, str, str, list[list[str]], list[str]]] = []

    # 1. Inverter series from verified upstream JSON
    for rng_name, meta in UPSTREAM_RANGE_SPECS.items():
        rows = _build_rows_from_upstream(meta["profiles"], ref_data, meta["category"])
        if rng_name == "P3_H3_Smart_Common" and pdf_tables:
            # Augment with H3 Smart / KH control registers from official V1.05.05.00 PDF
            smart_pdf_addrs = {45003, 45005, 45007, 46618, 46619}
            extra_recs = [
                r for r in pdf_tables if r[0] in smart_pdf_addrs and "reserve" not in r[6].lower()
            ]
            extra_rows = _pdf_rows_to_webdyn_rows(extra_recs, meta["category"])
            occ_s: set[tuple[str, ...]] = set()
            for r in rows:
                occ_s.update(_occupied_slots(r[1], r[2], r[3]))
            tags_s = {r[6] for r in rows if r[6]}
            for er in extra_rows:
                sl = _occupied_slots(er[1], er[2], er[3])
                if sl and not (sl & occ_s):
                    occ_s.update(sl)
                    if er[6] and er[6] in tags_s:
                        er[6] = ""
                    elif er[6]:
                        tags_s.add(er[6])
                    rows.append(er)
            rows.sort(key=lambda r: (int(r[1]), int(r[2].split("_", 1)[0])))
        if rows:
            specs_to_emit.append(
                (rng_name, meta["prefix"], meta["category"], meta["model"], rows, meta["sources"])
            )

    # 1.b Sanitize & enrich unified P3_H3_Pro with V1.05.05.00 PDF
    pro_src = _find_range_csv(target_roots, "P3_H3_Pro", "INV_FoxESS_P3_H3_Pro_Generic.csv")
    if pro_src is not None and pdf_tables:
        pro_rows = _sanitize_p3_h3_pro_rows(pro_src, pdf_tables)
        if pro_rows:
            specs_to_emit.append(
                (
                    "P3_H3_Pro",
                    "INV",
                    "Inverter",
                    "P3_H3_Pro Generic",
                    pro_rows,
                    [
                        "FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf",
                        "FoxESS-P3-5.0-SH-P3-15.0-SH-Oswiadczenie.pdf",
                    ],
                )
            )

    # 1.c Sanitize R_Series (strip \x92 mojibake & '%, fix 0.11 -> 0.10 on 40300, add BMS temp units)
    r_src = _find_range_csv(target_roots, "R_Series", "INV_FoxESS_R_Series_Generic.csv")
    if r_src is not None:
        r_rows = _sanitize_r_series_rows(r_src)
        if r_rows:
            specs_to_emit.append(
                (
                    "R_Series",
                    "INV",
                    "Inverter",
                    "R_Series Generic",
                    r_rows,
                    [
                        "FoxESS RSeries xml file.xml",
                        "RSeries - Sunspec_Modbus_FOXESS_V1.06.pdf",
                        "FR-R-Series-Datasheet-4.20.pdf",
                    ],
                )
            )

    # 1.d Upgrade R_V_H3plus_GmaxPlus (Model 701 SF/tags + Model 704 & 43142=85 controls)
    rv_src = _find_range_csv(
        target_roots, "R_V_H3plus_GmaxPlus", "INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv"
    )
    if rv_src is not None:
        rv_rows = _upgrade_rv_h3plus_gmaxplus_rows(rv_src)
        if rv_rows:
            specs_to_emit.append(
                (
                    "R_V_H3plus_GmaxPlus",
                    "INV",
                    "Inverter",
                    "R_V_H3plus_GmaxPlus Generic",
                    rv_rows,
                    [
                        "R&V&H3plus&GmaxPlus-_Sunspec_Modbus_FOXESS_V1.08(20260514).pdf",
                        "RVH3plus- Sunspec_Modbus_FOXESS_V1.07(20250909).pdf",
                    ],
                )
            )

    # 2. Dedicated High-Voltage Battery range (ECS / EP / Mira / Cube / BMS1 & BMS2; strip reserves)
    bms_records = [
        r
        for r in pdf_tables
        if ((37000 <= r[0] <= 38799) or (53412 <= r[0] <= 53415)) and "reserve" not in r[6].lower()
    ]
    if bms_records:
        bms_rows = _pdf_rows_to_webdyn_rows(bms_records, "Battery")
        if bms_rows:
            specs_to_emit.append(
                (
                    "Battery_HV_ECS_EP_Mira",
                    "BAT",
                    "Battery",
                    "Battery_HV_ECS_EP_Mira Generic",
                    bms_rows,
                    [
                        "FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf",
                        "FoxESS_Modbus_Protocol_V1.05.04.00.pdf",
                        "EN-Mini-Qube-datasheet-V1.1-20250523-2.pdf",
                        "Fox_ESS_MQ2200_User_Manual.pdf",
                    ],
                )
            )

    # 3. Sanitize G_MAX C&I BESS (strip reserves & '%, remove false CMD_ON on FC4 763, fix FC3/FC4 actions)
    gmax_src = _find_range_csv(target_roots, "G_MAX", "BAT_FoxESS_G_MAX_Generic.csv")
    if gmax_src is not None:
        gmax_rows = _sanitize_gmax_rows(gmax_src)
        if gmax_rows:
            specs_to_emit.append(
                (
                    "G_MAX",
                    "BAT",
                    "Battery",
                    "G_MAX Generic",
                    gmax_rows,
                    ["G-MAX Communication Protocol modbusTcp-EN-20250425(1).xlsx"],
                )
            )

    emitted_primary: dict[str, Path] = {}
    for root in target_roots:
        if not root.exists():
            continue
        for rng_name, prefix, category, model, rows, _src_names in specs_to_emit:
            manufacturer_root = root / "FoxESS"
            rng_dir = find_manufacturer_range(manufacturer_root, rng_name)
            if rng_dir is None:
                parent = manufacturer_root / category if root.name == "production" else manufacturer_root
                rng_dir = parent / rng_name
            wpm_dir = rng_dir / "WebdynSunPM"
            wsun_dir = rng_dir / "WebdynSun"
            wpm_dir.mkdir(parents=True, exist_ok=True)
            wsun_dir.mkdir(parents=True, exist_ok=True)

            base = f"{prefix}_FoxESS_{rng_name}_Generic"
            csv_path = wpm_dir / f"{base}.csv"
            ini_path = wsun_dir / f"{base}.ini"

            csv_text = _rows_to_csv_text(category, model, rows)
            with staged_text_output(str(csv_path), encoding="utf-8") as fp:
                fp.write(csv_text)
            ok_csv, issues = verify_file_pillars(csv_path, strict_crlf=True)
            if not ok_csv:
                raise RuntimeError(f"FoxESS range {rng_name} failed 5 Pillars: {issues}")

            convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path)
            ok_ini, ini_issues = verify_webdynsun_ini(ini_path)
            if not ok_ini:
                raise RuntimeError(f"FoxESS range {rng_name} .ini invalid: {ini_issues}")

            update_range_versions(
                rng_dir, category=rng_dir.parent.name if rng_dir.parent != manufacturer_root else None
            )
            if rng_name not in emitted_primary:
                emitted_primary[rng_name] = csv_path

    return emitted_primary


__all__ = [
    "CANONICAL_FOXESS_RANGES",
    "UPSTREAM_RANGE_SPECS",
    "generate_all_foxess_ranges",
    "validate_foxess_catalog",
]
