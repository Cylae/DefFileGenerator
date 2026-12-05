#!/usr/bin/env python3
"""
FoxESS Complete Dual-Target Definitions Engine.

Generates certified WebdynSunPM (.csv) and WebdynSun Classic (.ini) Generic
definitions for ALL FoxESS inverter, battery, meter, and sensor ranges using:
  1. Official FoxESS Modbus Protocol PDFs in `sources/manuals/FoxESS/`.
  2. Verified `nathanmarlor/foxess_modbus` MIT register reference JSON in
     `sources/manuals/FoxESS/foxess_modbus_upstream_reference.json`.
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
from DefFileGenerator.range_consolidator import _occupied_slots
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini

REPO_ROOT = Path(__file__).resolve().parent.parent
FOXESS_MANUALS_DIR = REPO_ROOT / "sources" / "manuals" / "FoxESS"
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

# Canonical production ranges. Legacy folders are intentionally retained for
# backwards compatibility, but they must never replace these nine targets.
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


def validate_foxess_catalog(production_root: Path) -> list[str]:
    """Return deterministic layout errors for the canonical FoxESS catalog.

    Legacy ranges are allowed and ignored. This validator is deliberately
    read-only so it can run in CI before any generator writes outputs.
    """
    fox_root = production_root / "FoxESS"
    errors: list[str] = []
    if not fox_root.is_dir():
        return [f"missing FoxESS root: {fox_root}"]
    actual = {p.name for p in fox_root.iterdir() if p.is_dir()}
    for range_name in CANONICAL_FOXESS_RANGES:
        range_dir = fox_root / range_name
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
            slots = _occupied_slots(fc, addr, dtype)
            if not slots or (slots & occupied):
                continue

            name = Generator.sanitize_csv_field(str(rec.get("name", "")).strip() or f"Reg_{addr}")
            scale = float(rec.get("scale", 1.0) or 1.0)
            unit = Generator.sanitize_csv_field(str(rec.get("unit", "")).strip())
            if "temp" in name.lower() and not unit:
                unit = "°C"
            writable = bool(rec.get("writable", False))
            if writable:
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

        unit = (
            "" if raw_unit.upper() in ("", "N/A", "-") else Generator.sanitize_csv_field(raw_unit)
        )
        name = _clean_foxess_pdf_name(raw_name)
        if "temperature" in name.lower() and not unit and "status" not in name.lower():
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


def generate_all_foxess_ranges(target_roots: list[Path]) -> dict[str, Path]:
    """
    Generate all FoxESS Generic ranges (inverters, batteries, meters, sensors) across
    target roots using verified PDF & upstream references.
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
            occ_s = set()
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

    # 1.b Enrich unified P3_H3_Pro with any missing non-reserve registers from V1.05.05.00 PDF
    import csv as _csv

    pro_src = None
    for root in target_roots:
        cand = root / "FoxESS" / "P3_H3_Pro" / "WebdynSunPM" / "INV_FoxESS_P3_H3_Pro_Generic.csv"
        if cand.is_file():
            pro_src = cand
            break
    if pro_src is not None and pdf_tables:
        with open(pro_src, encoding="utf-8-sig") as fp:
            pro_rows = list(_csv.reader(fp, delimiter=";"))[1:]
        if pro_rows:
            # Strip any duplicate whole-word row on an address already expanded as BITS
            bits_addrs = {r[2].split("_")[0] for r in pro_rows if r[3] == "BITS"}
            pro_rows = [
                r for r in pro_rows if not (r[3] != "BITS" and r[2].split("_")[0] in bits_addrs)
            ]
            occ_p = set()
            seen_p_tags = set()
            existing_base_addrs = set()
            for r in pro_rows:
                occ_p.update(_occupied_slots(r[1], r[2], r[3]))
                existing_base_addrs.add(r[2].split("_")[0])
                if r[6].strip():
                    seen_p_tags.add(r[6].strip())
            pdf_all_recs = [r for r in pdf_tables if r[6].strip() and "reserve" not in r[6].lower()]
            cand_rows = _pdf_rows_to_webdyn_rows(pdf_all_recs, "Inverter")
            for cr in cand_rows:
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

    # 2. Dedicated High-Voltage Battery range (ECS / EP / Mira / Cube / BMS1 & BMS2)
    bms_records = [r for r in pdf_tables if (37000 <= r[0] <= 38799) or (53412 <= r[0] <= 53415)]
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

    emitted_primary: dict[str, Path] = {}
    for root in target_roots:
        if not root.exists():
            continue
        for rng_name, prefix, category, model, rows, _src_names in specs_to_emit:
            rng_dir = root / "FoxESS" / rng_name
            wpm_dir = rng_dir / "WebdynSunPM"
            wsun_dir = rng_dir / "WebdynSun"
            src_dir = rng_dir / "sources"
            wpm_dir.mkdir(parents=True, exist_ok=True)
            wsun_dir.mkdir(parents=True, exist_ok=True)
            src_dir.mkdir(parents=True, exist_ok=True)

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

            if rng_name not in emitted_primary:
                emitted_primary[rng_name] = csv_path

    return emitted_primary


__all__ = [
    "CANONICAL_FOXESS_RANGES",
    "UPSTREAM_RANGE_SPECS",
    "generate_all_foxess_ranges",
    "validate_foxess_catalog",
]
