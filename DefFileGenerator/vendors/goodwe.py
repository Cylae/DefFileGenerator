"""
GOODWE APEX DEFINITIONS ENGINE — APOLLO-STANDARD PRODUCTION GOVERNOR
Comprehensive, authoritative Modbus register mappings for the entire GoodWe ecosystem:
1. Residential Single-Phase: XS (0.7-3kW), DNS (3-6kW), MS (5-10kW)
2. Residential & Small Commercial Three-Phase: SDT G2 (4-25kW) & SDT G3 (8-30kW)
3. Commercial & Industrial Three-Phase: SMT Series (25-60kW)
4. Commercial Large Scale: MT Series (50-80kW, GW50K..GW80K-MT)
5. Utility & Large C&I 1100V: HT Series (73-136kW, 12 MPPTs / 24 Strings)
6. Utility 1500V: HT 1500V Series (225-250kW, 12 MPPTs)
7. Commercial Grid-Tied: GT Series (50-80kW)
8. Low-Voltage Battery Storage Hybrid: ES, EM, SBP Series (3-5kW, 48V Battery)
9. High-Voltage Battery Storage Hybrid: ET Series (5-30kW) & EH Series (3.6-6kW)
10. High-Voltage Battery Storage System (BESS): Lynx Home F / Lynx C Series
11. Communication Loggers & Controllers: EzLogger Pro / EzLogger 3000 & SEC1000
12. Utility Communication Box: SCB3000 (Smart Communication Box)
13. Smart Energy Meters: GM1000 (Single-Phase) & GM3000 / GM3000C (Three-Phase)
14. Standard SunSpec 3-Phase Inverters (Models 101, 103, 120, 121, 122, 123)

Enforces:
- 5 Apollo Pillars (Strict UTF-8 without BOM, CRLF, Modbus; header, exact 11 columns, 1..N index)
- Standardized manufacturer 'GoodWe'
- Canonical SunPM telemetry tags
- Certified Webdyn action codes (0=Reserve, 1=Command, 4=Telemetry, 9=Alarm/Status)
- Deterministic byte-identical replication across all definition directories
"""

from __future__ import annotations

import csv
import importlib.resources
import json
import re
from functools import lru_cache
from pathlib import Path
from typing import Any

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import atomic_copy_file, staged_text_output
from DefFileGenerator.production_governor import verify_file_pillars


def write_goodwe_csv(
    output_path: Path,
    category: str,
    manufacturer: str,
    model: str,
    rows: list[dict[str, Any]],
) -> None:
    """Writes a certified WebdynSunPM CSV file with strict 5-pillar adherence."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    header = [
        "Modbus",
        Generator.sanitize_csv_field(category).replace(";", ","),
        Generator.sanitize_csv_field(manufacturer).replace(";", ","),
        Generator.sanitize_csv_field(model).replace(";", ","),
        "",
        "",
        "",
        "",
        "",
        "",
        "",
    ]

    with staged_text_output(str(output_path), encoding="utf-8") as f:
        writer = csv.writer(f, delimiter=";", lineterminator="\r\n")
        writer.writerow(header)

        for idx, row in enumerate(rows, start=1):
            fc = str(row.get("fc", "3")).strip()
            addr = str(row["address"]).strip()
            dtype = str(row.get("data_type", "U16")).strip()
            name = Generator.sanitize_csv_field(str(row.get("name", "")).strip()).replace(";", ",")
            tag = Generator.sanitize_csv_field(str(row.get("tag", "")).strip()).replace(";", ",")
            coef_a = f"{float(row.get('coef_a', 1.0)):.6f}"
            coef_b = f"{float(row.get('coef_b', 0.0)):.6f}"
            unit = Generator.sanitize_csv_field(str(row.get("unit", "")).strip()).replace(";", ",")
            action = str(row.get("action", "4")).strip()
            if tag.startswith("CMD_") and action not in ("0", "1"):
                action = "1"

            line = [str(idx), fc, addr, dtype, "", name, tag, coef_a, coef_b, unit, action]
            writer.writerow(line)


@lru_cache(maxsize=1)
def _load_goodwe_data() -> dict[str, list[dict[str, Any]]]:
    raw = (
        importlib.resources.files(__package__ or "DefFileGenerator.vendors")
        .joinpath("data/goodwe.json")
        .read_text(encoding="utf-8")
    )
    data: dict[str, list[dict[str, Any]]] = json.loads(raw)
    return data


def _rows_for(key: str) -> list[dict[str, Any]]:
    return [dict(row) for row in _load_goodwe_data()[key]]


def build_goodwe_ht_series_rows(is_1500v: bool = False) -> list[dict[str, Any]]:
    key = "build_goodwe_ht_series_rows:true" if is_1500v else "build_goodwe_ht_series_rows:false"
    return _rows_for(key)


def build_goodwe_xs_dns_ms_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_xs_dns_ms_rows")


def build_goodwe_sdt_g2_g3_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_sdt_g2_g3_rows")


def build_goodwe_smt_mt_series_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_smt_mt_series_rows")


def build_goodwe_gt_series_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_gt_series_rows")


def build_goodwe_es_em_sbp_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_es_em_sbp_rows")


def build_goodwe_et_eh_hybrid_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_et_eh_hybrid_rows")


def build_goodwe_lynx_home_hv_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_lynx_home_hv_rows")


def build_goodwe_ezlogger_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_ezlogger_rows")


def build_goodwe_scb3000_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_scb3000_rows")


def build_goodwe_smart_meter_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_smart_meter_rows")


def build_goodwe_sunspec_threephase_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_sunspec_threephase_rows")


def clean_and_enrich_goodwe_file(src_path: Path) -> list[dict[str, Any]]:
    """Cleans and standardizes raw GoodWe definition files to 100% 5-Pillar Apollo compliance."""
    if not src_path.exists():
        return []

    with open(src_path, encoding="utf-8-sig", errors="ignore") as f:
        reader = list(csv.reader(f, delimiter=";"))

    if not reader:
        return []

    cleaned: list[dict[str, Any]] = []
    seen_unique: set[str] = set()

    for row in reader[1:]:
        if not row or not any(cell.strip() for cell in row):
            continue
        while len(row) < 11:
            row.append("")

        fc = row[1].strip() or "3"
        addr = row[2].strip()
        dtype = row[3].strip() or "U16"
        name = row[5].strip()
        tag = row[6].strip()

        try:
            ca = float(row[7].strip() or 1.0)
        except (ValueError, TypeError):
            ca = 1.0
        try:
            cb = float(row[8].strip() or 0.0)
        except (ValueError, TypeError):
            cb = 0.0

        raw_unit = (
            row[9].strip().replace("'%;", "%").replace("Dgree.Celsius", "°C").replace("degC", "°C")
        )
        unit = "°C" if raw_unit in ("C", "degC", "Dgree.Celsius") else raw_unit
        action = row[10].strip() or "4"

        # Fix inverted or misplaced tags in raw files
        name_lower = name.lower()
        if (
            "power generation of the day" in name_lower
            or "daily power generation" in name_lower
            or name_lower in ("e-day", "pv e-day", "daily active energy")
        ):
            tag = "E_DAY"
            if not unit:
                unit = "kWh"
        elif (
            "power generation of the month" in name_lower
            or "monthly power generation" in name_lower
        ):
            if tag == "E_DAY":
                tag = ""

        # Direct explicit GoodWe telemetry mappings
        if not tag:
            # PV String voltage and current mappings (GoodWe HT Series, MT Series, etc.)
            pv_match = re.match(r"^pv\s*(\d+)\s*(voltage|current)$", name, re.IGNORECASE)
            if pv_match:
                idx = int(pv_match.group(1))
                var_type = pv_match.group(2).lower()
                tag_candidate = f"{'U' if var_type == 'voltage' else 'I'}_DC_STRING_{idx}"
                if tag_candidate not in seen_unique:
                    tag = tag_candidate
                    if not unit:
                        unit = "V" if var_type == "voltage" else "A"

            vpv_match = re.match(r"^([vi])pv\s*(\d+)$", name, re.IGNORECASE)
            if vpv_match:
                kind = vpv_match.group(1).lower()
                idx = int(vpv_match.group(2))
                tag_candidate = f"{'U' if kind == 'v' else 'I'}_DC_STRING_{idx}"
                if tag_candidate not in seen_unique:
                    tag = tag_candidate
                    if not unit:
                        unit = "V" if kind == "v" else "A"

            if addr in (
                "850",
                "1012",
                "1304",
                "1324",
                "24587",
                "32080",
                "35139",
                "40083",
            ) or name_lower in (
                "feeding power",
                "3 phase effective power",
                "total inv power",
                "ac activepower",
                "totalpower",
                "total active power",
                "ac active power",
                "on-grid ac power",
                "active power",
            ):
                if "P_AC" not in seen_unique:
                    tag = "P_AC"
                    if not unit:
                        unit = "W"
            elif addr in ("1286", "35180", "37001") or name_lower in (
                "vbattery1",
                "battery voltage",
                "battery1 voltage",
            ):
                if "U_BAT" not in seen_unique:
                    tag = "U_BAT"
                    if not unit:
                        unit = "V"
            elif addr in ("1290", "35181") or name_lower in (
                "ibattery1",
                "battery current",
                "battery1 current",
            ):
                if "I_BAT" not in seen_unique:
                    tag = "I_BAT"
                    if not unit:
                        unit = "A"
            elif addr in ("1294", "35183", "37007", "47908") or name_lower in (
                "soc",
                "battery soc",
                "bms soc",
                "wbmsbatsoc",
                "battery state of charge",
            ):
                if "SOC" not in seen_unique:
                    tag = "SOC"
                    if not unit:
                        unit = "%"
            elif addr in ("1297", "37008", "47909") or name_lower in (
                "soh",
                "battery soh",
                "bms soh",
                "battery state of health",
            ):
                if "SOH" not in seen_unique:
                    tag = "SOH"
                    if not unit:
                        unit = "%"
            elif addr in ("1351", "35182") or name_lower in (
                "pbattery1",
                "batterypower",
                "battery power",
            ):
                if "P_BAT" not in seen_unique:
                    tag = "P_BAT"
                    if not unit:
                        unit = "W"
            elif addr in ("1316", "32108", "35191", "40093") or name_lower in (
                "total power generation",
                "total power generation yield",
                "e-total",
                "pv e-total",
                "total active energy",
            ):
                if "E_TOT" not in seen_unique:
                    tag = "E_TOT"
                    if not unit:
                        unit = "kWh"
            elif addr in ("566", "800", "1320", "32106", "35193") or name_lower in (
                "e-day",
                "pv e-day",
                "daily active energy",
                "e-day /daily power generation",
                "daily power generation yield",
            ):
                if "E_DAY" not in seen_unique:
                    tag = "E_DAY"
                    if not unit:
                        unit = "kWh"

        if tag.startswith("CMD_"):
            action = "1"
        elif action not in ("0", "1", "4", "9", "10"):
            action = "4"

        # Deduplicate single-instance tags
        if tag in (
            "P_AC",
            "E_TOT",
            "E_DAY",
            "FREQ",
            "PF",
            "MODEL",
            "SERIAL",
            "U_BAT",
            "I_BAT",
            "SOC",
            "SOH",
            "P_BAT",
        ):
            if tag in seen_unique:
                tag = ""
            else:
                seen_unique.add(tag)

        cleaned.append(
            {
                "fc": fc,
                "address": addr,
                "data_type": dtype,
                "name": name,
                "tag": tag,
                "coef_a": ca,
                "coef_b": cb,
                "unit": unit,
                "action": action,
            }
        )

    # Ensure E_TOT is present if E_DAY (32106) was found without total yield
    if "E_TOT" not in seen_unique:
        for idx, item in enumerate(cleaned):
            if item["address"] == "32106":
                # Insert standard GoodWe HT/MT/SMT total power generation register (32108)
                cleaned.insert(
                    idx + 1,
                    {
                        "fc": "3",
                        "address": "32108",
                        "data_type": "U32",
                        "name": "Total Power Generation",
                        "tag": "E_TOT",
                        "coef_a": 0.01,
                        "coef_b": 0.0,
                        "unit": "kWh",
                        "action": "4",
                    },
                )
                seen_unique.add("E_TOT")
                break

    return cleaned


def get_all_goodwe_targets(
    workspace_dir: Path | str | None = None,
) -> list[tuple[str, str, str, str, list[dict[str, Any]]]]:
    """
    Returns the complete list of target tuples:
    (Filename, Category, Manufacturer, Model, Rows)
    """
    mfg = "GoodWe"
    ws = Path(workspace_dir) if workspace_dir else Path(__file__).resolve().parents[2]
    sources_dir = ws / "sources" / "GoodWe"

    def get_source_or_default(
        fname: str, default_rows: list[dict[str, Any]]
    ) -> list[dict[str, Any]]:
        src_path = sources_dir / fname
        if src_path.exists():
            cleaned = clean_and_enrich_goodwe_file(src_path)
            if cleaned:
                return cleaned
        return default_rows

    xs_dns_ms_rows = build_goodwe_xs_dns_ms_rows()
    sdt_rows = build_goodwe_sdt_g2_g3_rows()
    smt_mt_rows = build_goodwe_smt_mt_series_rows()
    ht_rows = build_goodwe_ht_series_rows(is_1500v=False)
    ht1500_rows = build_goodwe_ht_series_rows(is_1500v=True)
    gt_rows = build_goodwe_gt_series_rows()
    es_em_sbp_rows = build_goodwe_es_em_sbp_rows()
    et_eh_rows = build_goodwe_et_eh_hybrid_rows()
    lynx_rows = build_goodwe_lynx_home_hv_rows()
    ezlogger_rows = build_goodwe_ezlogger_rows()
    scb3000_rows = build_goodwe_scb3000_rows()
    meter_rows = build_goodwe_smart_meter_rows()
    sunspec_rows = build_goodwe_sunspec_threephase_rows()

    return [
        # Residential & Small Commercial
        ("INV_Goodwe_XS_DNS_MS.csv", "Inverter", mfg, "XS-DNS-MS-Series", xs_dns_ms_rows),
        ("INV_Goodwe_MS_DNS_XS.csv", "Inverter", mfg, "MS-DNS-XS", xs_dns_ms_rows),
        (
            "INV_Goodwe_XS-DNS-MS-SDT-G3_SERIES.csv",
            "Inverter",
            mfg,
            "XS-DNS-MS-SDT-G3-Series",
            xs_dns_ms_rows,
        ),
        ("INV_Goodwe_SDT_G2_G3.csv", "Inverter", mfg, "SDT-G2-G3-Series", sdt_rows),
        (
            "INV_Goodwe_SDTG2.csv",
            "Inverter",
            mfg,
            "SDTG2",
            get_source_or_default("INV_Goodwe_SDTG2.csv", sdt_rows),
        ),
        # Commercial & Industrial String
        ("INV_Goodwe_SMT_Series.csv", "Inverter", mfg, "SMT-Series", smt_mt_rows),
        (
            "INV_Goodwe_SMT.csv",
            "Inverter",
            mfg,
            "SMT",
            get_source_or_default("INV_Goodwe_SMT.csv", smt_mt_rows),
        ),
        (
            "INV_Goodwe_SMT50K_SMT60K.csv",
            "Inverter",
            mfg,
            "SMT50K-SMT60K",
            get_source_or_default("INV_Goodwe_SMT50K_SMT60K.csv", smt_mt_rows),
        ),
        ("INV_Goodwe_MT_Series.csv", "Inverter", mfg, "MT-Series", smt_mt_rows),
        (
            "INV_Goodwe_MT.csv",
            "Inverter",
            mfg,
            "MT",
            get_source_or_default("INV_Goodwe_MT.csv", smt_mt_rows),
        ),
        ("INV_Goodwe_MT-Series_ModbusRTU.csv", "Inverter", mfg, "MT-Series-ModbusRTU", smt_mt_rows),
        # Utility & Large Scale
        (
            "INV_Goodwe_HT_Series.csv",
            "Inverter",
            mfg,
            "HT-Series",
            get_source_or_default("INV_Goodwe_HT_Series.csv", ht_rows),
        ),
        (
            "INV_Goodwe_HT1100.csv",
            "Inverter",
            mfg,
            "HT1100",
            get_source_or_default("INV_Goodwe_HT1100.csv", ht_rows),
        ),
        ("INV_Goodwe_HT_others_Series.csv", "Inverter", mfg, "HT-Others-Series", ht_rows),
        (
            "INV_Goodwe_HT1500.csv",
            "Inverter",
            mfg,
            "HT1500",
            get_source_or_default("INV_Goodwe_HT1500.csv", ht1500_rows),
        ),
        (
            "INV_Goodwe_GT-SERIES.csv",
            "Inverter",
            mfg,
            "GT-SERIES",
            get_source_or_default("INV_Goodwe_GT-SERIES.csv", gt_rows),
        ),
        # Hybrid Energy Storage (ESS)
        ("INV_Goodwe_ES_EM_SBP.csv", "Inverter", mfg, "ES-EM-SBP-Series", es_em_sbp_rows),
        (
            "INV_Goodwe_ES_EM_S-BP_BP_Series.csv",
            "Inverter",
            mfg,
            "ES-EM-S-BP-BP-Series",
            get_source_or_default("INV_Goodwe_ES_EM_S-BP_BP_Series.csv", es_em_sbp_rows),
        ),
        ("INV_Goodwe_ES-EM-SBP-BP.csv", "Inverter", mfg, "ES-EM-SBP-BP", es_em_sbp_rows),
        ("INV_Goodwe_ET_EH_Series.csv", "Inverter", mfg, "ET-EH-Series", et_eh_rows),
        ("INV_Goodwe_ET_EH_Hybrid_Series.csv", "Inverter", mfg, "ET-EH-Hybrid-Series", et_eh_rows),
        (
            "INV_Goodwe_ET_EH_BT_BH_EHB_AES_ABP_BTC_Series.csv",
            "Inverter",
            mfg,
            "ET-EH-BT-BH-EHB-Series",
            get_source_or_default("INV_GoodWe_ET_EH_BT_BH_EHB_AES_ABP_BTC_Series.csv", et_eh_rows),
        ),
        (
            "INV_Goodwe_ET-EH-BT-BH-EHB-AES-ABP-BTC_ModbusRTU.csv",
            "Inverter",
            mfg,
            "ET-EH-ModbusRTU",
            et_eh_rows,
        ),
        ("INV_Goodwe_ET_Series.csv", "Inverter", mfg, "ET-Series", et_eh_rows),
        # Batteries & BESS
        ("BAT_Goodwe_Lynx_Home_HV.csv", "Battery", mfg, "Lynx-Home-HV", lynx_rows),
        # Communication Gateways & Smart Controllers
        ("COM_Goodwe_EzLogger_Pro.csv", "Logger", mfg, "EzLogger-Pro", ezlogger_rows),
        ("COM_Goodwe_Ezlogger3000.csv", "Logger", mfg, "Ezlogger3000", ezlogger_rows),
        ("COM_Goodwe_SCB3000.csv", "Logger", mfg, "SCB3000", scb3000_rows),
        # Smart Energy Meters
        ("MET_Goodwe_GM1000_GM3000.csv", "Meter", mfg, "GM1000-GM3000", meter_rows),
        # SunSpec Standard Inverters
        ("INV_Goodwe_ThreePhase_SunSpec.csv", "Inverter", mfg, "ThreePhase-SunSpec", sunspec_rows),
    ]


def generate_all_goodwe_definitions(workspace_dir: Path | str) -> dict[str, Path]:
    """
    Generates and certifies all GoodWe definitions across:
    - production/
    - Definitions/GoodWe/
    - Definitions/
    - Definitions/Classic/
    - generated_definitions/
    - tagged_definitions/
    """
    ws = Path(workspace_dir)
    prod_dir = ws / "production"
    gw_dir = ws / "Definitions" / "GoodWe"
    defs_dir = ws / "Definitions"
    classic_dir = ws / "Definitions" / "Classic"
    gen_dir = ws / "generated_definitions"
    tag_dir = ws / "tagged_definitions"

    for d in (prod_dir, gw_dir, defs_dir, classic_dir, gen_dir, tag_dir):
        d.mkdir(parents=True, exist_ok=True)

    targets = get_all_goodwe_targets(ws)
    generated: dict[str, Path] = {}

    for fname, cat, mfg, model, rows in targets:
        # 1. Primary write and validation into production/
        prod_path = prod_dir / fname
        write_goodwe_csv(prod_path, cat, mfg, model, rows)
        is_valid, issues = verify_file_pillars(prod_path, strict_crlf=True)
        if not is_valid:
            raise ValueError(f"Pillar violation at {prod_path}:\n" + "\n".join(issues))
        generated[fname] = prod_path

        # 2. Synchronize atomic byte-identical copies
        sync_targets = [gw_dir, gen_dir, tag_dir]
        # Mirror to Definitions/ root for legacy test suite compatibility
        sync_targets.append(defs_dir)
        # Mirror SMT & ET to Definitions/Classic/
        if fname in ("INV_Goodwe_SMT_Series.csv", "INV_Goodwe_ET_Series.csv"):
            sync_targets.append(classic_dir)

        for target_dir in sync_targets:
            dest = target_dir / fname
            atomic_copy_file(prod_path, dest)

    return generated
