"""
Apollo-Standard Master Definition Engine for Grand Classical Manufacturers:
Huawei, CHINT, SMA, Solplanet, Sungrow, GoodWe, Growatt, Fronius, SolarEdge, Socomec, Schneider, and Carlo Gavazzi.

Strictly aligned with WebdynSunPM specifications:
1. Sequential index 1..N
2. Standard naming: <PREFIX>_<Manufacturer>_<Model>.csv
3. Decimal Modbus addressing (or string length syntax <addr>_<len>)
4. Standard Modbus function codes (1, 2, 3, 4) & Webdyn action codes (0, 1, 4, 9, 10)
5. Canonical SunPM tags (unique single-tags per file), exact 11 columns, strict UTF-8 without BOM
6. Normalized protocol header: Modbus;
"""

from __future__ import annotations

import csv
import importlib.resources
import json
from functools import lru_cache
from pathlib import Path
from typing import Any

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import atomic_copy_file, staged_text_output
from DefFileGenerator.production_governor import verify_file_pillars


def write_certified_csv(
    output_path: Path,
    category: str,
    manufacturer: str,
    model: str,
    registers: list[dict[str, Any]],
) -> None:
    """
    Writes a strictly compliant WebdynSunPM CSV definition file in UTF-8 without BOM.
    Ensures sequential 1..N index, 11 columns, 6-decimal coefficients, and sanitized fields.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with staged_text_output(str(output_path), encoding="utf-8") as fp:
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
            unit = Generator.sanitize_unit(str(reg.get("unit", "")).strip())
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

    # Validate against 5 Apollo Pillars
    is_valid, issues = verify_file_pillars(output_path)
    if not is_valid:
        raise ValueError(
            f"Validation failed for generated file {output_path.name}:\n" + "\n".join(issues)
        )


@lru_cache(maxsize=1)
def _load_classic_data() -> dict[str, list[dict[str, Any]]]:
    raw = (
        importlib.resources.files(__package__ or "DefFileGenerator.vendors")
        .joinpath("data/classic.json")
        .read_text(encoding="utf-8")
    )
    data: dict[str, list[dict[str, Any]]] = json.loads(raw)
    return data


def _rows_for(key: str) -> list[dict[str, Any]]:
    return [dict(row) for row in _load_classic_data()[key]]


def build_chint_dtsu666_rows() -> list[dict[str, Any]]:
    return _rows_for("build_chint_dtsu666_rows")


def build_chint_ddsu666_rows() -> list[dict[str, Any]]:
    return _rows_for("build_chint_ddsu666_rows")


def build_chint_dtsu666_h_rows() -> list[dict[str, Any]]:
    return _rows_for("build_chint_dtsu666_h_rows")


def build_sma_sunny_tripower_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_sunny_tripower_rows")


def build_sma_core1_core2_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_core1_core2_rows")


def build_huawei_sun2000_m3_rows() -> list[dict[str, Any]]:
    return _rows_for("build_huawei_sun2000_m3_rows")


def build_huawei_sun2000_utility_rows() -> list[dict[str, Any]]:
    return _rows_for("build_huawei_sun2000_utility_rows")


def build_solplanet_asw_three_phase_rows() -> list[dict[str, Any]]:
    return _rows_for("build_solplanet_asw_three_phase_rows")


def build_sungrow_sg_series_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sungrow_sg_series_rows")


def build_goodwe_smt_series_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_smt_series_rows")


def build_goodwe_et_series_rows() -> list[dict[str, Any]]:
    return _rows_for("build_goodwe_et_series_rows")


def build_growatt_max_series_rows() -> list[dict[str, Any]]:
    return _rows_for("build_growatt_max_series_rows")


def build_fronius_symo_primo_gen24_rows() -> list[dict[str, Any]]:
    return _rows_for("build_fronius_symo_primo_gen24_rows")


def build_solaredge_se_series_rows() -> list[dict[str, Any]]:
    return _rows_for("build_solaredge_se_series_rows")


def build_socomec_diris_countis_rows() -> list[dict[str, Any]]:
    return _rows_for("build_socomec_diris_countis_rows")


def build_schneider_pm5000_iem3000_rows() -> list[dict[str, Any]]:
    return _rows_for("build_schneider_pm5000_iem3000_rows")


def build_carlo_gavazzi_em24_em300_rows() -> list[dict[str, Any]]:
    return _rows_for("build_carlo_gavazzi_em24_em300_rows")


def get_all_classic_targets() -> list[tuple[str, str, str, str, list[dict[str, Any]]]]:
    """
    Returns the comprehensive list of targets for all grand classic manufacturers.
    Tuple structure: (filename, category, manufacturer, model, row_builder)
    """
    return [
        # CHINT
        ("MET_Chint_DTSU666.csv", "Meter", "CHINT", "DTSU666", build_chint_dtsu666_rows()),
        ("MET_Chint_DDSU666.csv", "Meter", "CHINT", "DDSU666", build_chint_ddsu666_rows()),
        ("MET_Chint_DTSU666-H.csv", "Meter", "CHINT", "DTSU666-H", build_chint_dtsu666_h_rows()),
        # HUAWEI
        (
            "INV_Huawei_SUN2000-M3.csv",
            "Inverter",
            "Huawei",
            "SUN2000-M3",
            build_huawei_sun2000_m3_rows(),
        ),
        (
            "INV_Huawei_SUN2000-Utility.csv",
            "Inverter",
            "Huawei",
            "SUN2000-Utility",
            build_huawei_sun2000_utility_rows(),
        ),
        ("MET_Huawei_DTSU666-H.csv", "Meter", "Huawei", "DTSU666-H", build_chint_dtsu666_h_rows()),
        # SMA
        (
            "INV_SMA_SunnyTripower.csv",
            "Inverter",
            "SMA",
            "SunnyTripower",
            build_sma_sunny_tripower_rows(),
        ),
        ("INV_SMA_Core1_Core2.csv", "Inverter", "SMA", "Core1-Core2", build_sma_core1_core2_rows()),
        # SOLPLANET
        (
            "INV_Solplanet_ASW_ThreePhase.csv",
            "Inverter",
            "Solplanet",
            "ASW_ThreePhase",
            build_solplanet_asw_three_phase_rows(),
        ),
        # SUNGROW
        (
            "INV_Sungrow_SG_Series.csv",
            "Inverter",
            "Sungrow",
            "SG-Series",
            build_sungrow_sg_series_rows(),
        ),
        # GOODWE
        (
            "INV_Goodwe_SMT_Series.csv",
            "Inverter",
            "GoodWe",
            "SMT-Series",
            build_goodwe_smt_series_rows(),
        ),
        (
            "INV_Goodwe_ET_Series.csv",
            "Inverter",
            "GoodWe",
            "ET-Series",
            build_goodwe_et_series_rows(),
        ),
        # GROWATT
        (
            "INV_Growatt_MAX_Series.csv",
            "Inverter",
            "Growatt",
            "MAX-Series",
            build_growatt_max_series_rows(),
        ),
        # FRONIUS
        (
            "INV_Fronius_Symo_Primo_Gen24.csv",
            "Inverter",
            "Fronius",
            "Symo-Primo-Gen24",
            build_fronius_symo_primo_gen24_rows(),
        ),
        # SOLAREDGE
        (
            "INV_SolarEdge_SE_Series.csv",
            "Inverter",
            "SolarEdge",
            "SE-Series",
            build_solaredge_se_series_rows(),
        ),
        # SOCOMEC
        (
            "MET_Socomec_Diris_A_Countis_E.csv",
            "Meter",
            "Socomec",
            "Diris-A-Countis-E",
            build_socomec_diris_countis_rows(),
        ),
        # SCHNEIDER
        (
            "MET_Schneider_PM5000_IEM3000.csv",
            "Meter",
            "Schneider",
            "PM5000-iEM3000",
            build_schneider_pm5000_iem3000_rows(),
        ),
        # CARLO GAVAZZI
        (
            "MET_CarloGavazzi_EM24_EM300.csv",
            "Meter",
            "CarloGavazzi",
            "EM24-EM300",
            build_carlo_gavazzi_em24_em300_rows(),
        ),
    ]


def generate_all_classic_definitions(
    workspace_dir: Path | str,
) -> dict[str, Path]:
    """
    Compiles and writes all certified definitions for grand classic manufacturers.
    Deploys across:
    - production/
    - Definitions/Classic/
    - generated_definitions/
    - tagged_definitions/
    """
    ws = Path(workspace_dir)
    prod_dir = ws / "production"
    gen_dir = ws / "generated_definitions"
    tag_dir = ws / "tagged_definitions"
    def_classic_dir = ws / "Definitions" / "Classic"

    for d in (prod_dir, gen_dir, tag_dir, def_classic_dir):
        d.mkdir(parents=True, exist_ok=True)

    targets = get_all_classic_targets()
    generated: dict[str, Path] = {}

    for fname, cat, mfg, model, rows in targets:
        # 1. Primary write and validation into production/
        prod_path = prod_dir / fname
        write_certified_csv(prod_path, cat, mfg, model, rows)
        is_valid, issues = verify_file_pillars(prod_path, strict_crlf=True)
        if not is_valid:
            raise ValueError(f"Pillar violation at {prod_path}:\n" + "\n".join(issues))
        generated[fname] = prod_path

        # 2. Synchronize atomic byte-identical copies across target directories
        for target_dir in (gen_dir, tag_dir, def_classic_dir):
            dest = target_dir / fname
            atomic_copy_file(prod_path, dest)

    return generated
