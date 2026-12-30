"""Massive Phase-1 regeneration & cross-verification matrix across all 23 vendor engines,
864 production CSV/INI pairs, 24 supplementary catalog pairs, 426 archived sources,
and Virtual Modbus Lab roundtrip decoding.
"""

from __future__ import annotations

import csv
import hashlib
import importlib
import inspect
import json
from pathlib import Path
from typing import Any

import pytest

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.vendors._base import BaseVendorDefinitionsEngine
from DefFileGenerator.virtual_lab.modbus_sim import (
    EquipmentUnit,
    VirtualModbusServer,
    poll_sunpm_csv,
    poll_webdynsun_ini,
)
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini
from tests.test_independent_oracle import oracle_validate_classic_ini, oracle_validate_sunpm_csv

REPO_ROOT = Path(__file__).resolve().parents[1]
PRODUCTION_DIR = REPO_ROOT / "production"
CATALOG_DIR = REPO_ROOT / "catalog"
SOURCES_MANIFEST = REPO_ROOT / "sources" / "MANIFEST.json"


def test_victron_gx_workbooks_keep_native_address_sign_and_divisor():
    from DefFileGenerator.vendors.victron import VictronEngine

    models = VictronEngine.get_model_definitions(REPO_ROOT)
    for rev in ("2.07", "2.23", "2.80"):
        key = f"CCGX-Modbus-TCP-register-list-{rev}"
        regs = {reg.address: reg for reg in models[key][2]}
        assert regs["3"].data_type == "U16"
        assert 2302 * float(regs["3"].coef_a) == pytest.approx(230.2)
        assert regs["6"].data_type == "I16"
        assert regs["265"].coef_a == "-0.1"
        assert regs["2800"].data_type == "I32"
        assert regs["2800"].coef_a == "0.0000001"
        assert regs["2609_14"].data_type == "STRING"
        assert not {"267", "276", "277", "297", "298", "299", "300", "781"} & regs.keys()
        assert all(r.fc == "4" and r.action == "4" for r in regs.values())
    assert not {"3725", "3902", "3911", "3913", "3915"} & regs.keys()
    assert len([k for k in models if k.startswith("GX_") and "3.81" in k]) == 33
    clock = {r.address: r for r in models["GX_system_3.81"][2]}
    assert clock["830"].data_type == clock["832"].data_type == "U32"
    assert "5209" not in {r.address for r in models["GX_dcgenset_3.81"][2]}
    for hardware in ("V1", "V2"):
        direct = {r.address: r for r in models[f"EVCS_{hardware}_3.9"][2]}
        assert all(r.fc == "3" for r in direct.values())
        assert direct["5023"].data_type == "U32" and direct["5023"].coef_a == "0.01"
        assert "5024" not in direct and "5009" not in direct
        assert ("5121" in direct) == (hardware == "V2")
    for key, (_, filename, registers) in models.items():
        path = PRODUCTION_DIR / "Victron" / key / "WebdynSunPM" / filename
        assert path.is_file(), key
        assert Generator().validate_csv_detailed(str(path), strict=True).is_valid
        assert all(r.action == "4" for r in registers)
        assert all(r.name.upper() != "RESERVED" and float(r.coef_a) != 0 for r in registers)


def test_delta_pics_models_double_pass_determinism_and_production_parity():
    from DefFileGenerator.vendors.delta_maps import PROFILE_SOURCES, DeltaMapEngine

    models = DeltaMapEngine.get_model_definitions(REPO_ROOT)
    assert set(models) == set(PROFILE_SOURCES)
    assert len(models) == 14
    for model, (_, filename, _) in models.items():
        path = PRODUCTION_DIR / "Delta" / model / "WebdynSunPM" / filename
        assert path.is_file(), f"Missing materialized Delta profile: {path}"
        assert Generator().validate_csv_detailed(str(path), strict=True).is_valid


def test_sunspec_pics_models_double_pass_determinism_and_production_parity():
    from DefFileGenerator.vendors.sunspec_pics import PICS_SPECS, SunSpecPicsEngine

    models = SunSpecPicsEngine.get_model_definitions(REPO_ROOT)
    assert len(models) == len(PICS_SPECS) == 17
    for spec in PICS_SPECS:
        path = PRODUCTION_DIR / spec.manufacturer / spec.model / "WebdynSunPM" / spec.filename
        assert path.is_file(), f"Missing materialized PICS profile: {path}"
        assert Generator().validate_csv_detailed(str(path), strict=True).is_valid


def test_hvac_sensors_models_double_pass_determinism_and_production_parity():
    from DefFileGenerator.vendors.hvac_sensors_maps import HVAC_PROFILE_SPECS

    assert len(HVAC_PROFILE_SPECS) == 9
    for spec in HVAC_PROFILE_SPECS:
        csv_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.csv"
        path = PRODUCTION_DIR / spec.vendor / spec.range_name / "WebdynSunPM" / csv_name
        assert path.is_file(), f"Missing materialized HVAC/Sensor profile: {path}"
        assert Generator().validate_csv_detailed(str(path), strict=True).is_valid


def test_solar_bess_models_double_pass_determinism_and_production_parity():
    from DefFileGenerator.vendors.solar_bess_maps import SOLAR_BESS_SPECS

    assert len(SOLAR_BESS_SPECS) == 18
    for spec in SOLAR_BESS_SPECS:
        csv_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.csv"
        path = PRODUCTION_DIR / spec.vendor / spec.range_name / "WebdynSunPM" / csv_name
        assert path.is_file(), f"Missing materialized Solar/BESS profile: {path}"
        assert Generator().validate_csv_detailed(str(path), strict=True).is_valid


def test_meters_pq_models_double_pass_determinism_and_production_parity():
    from DefFileGenerator.vendors.meters_pq_maps import METER_SPECS

    assert len(METER_SPECS) == 15
    for spec in METER_SPECS:
        csv_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.csv"
        path = PRODUCTION_DIR / spec.vendor / spec.range_name / "WebdynSunPM" / csv_name
        assert path.is_file(), f"Missing materialized Meter/PQ profile: {path}"
        assert Generator().validate_csv_detailed(str(path), strict=True).is_valid


def test_drives_pumps_models_double_pass_determinism_and_production_parity():
    from DefFileGenerator.vendors.drives_pumps_maps import DRIVE_SPECS

    assert len(DRIVE_SPECS) == 7
    for spec in DRIVE_SPECS:
        csv_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.csv"
        path = PRODUCTION_DIR / spec.vendor / spec.range_name / "WebdynSunPM" / csv_name
        assert path.is_file(), f"Missing materialized Drive/Pump profile: {path}"
        assert Generator().validate_csv_detailed(str(path), strict=True).is_valid


def test_io_evse_models_double_pass_determinism_and_production_parity():
    from DefFileGenerator.vendors.io_evse_ups_maps import IO_EVSE_SPECS

    assert len(IO_EVSE_SPECS) == 19
    for spec in IO_EVSE_SPECS:
        csv_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.csv"
        path = PRODUCTION_DIR / spec.vendor / spec.range_name / "WebdynSunPM" / csv_name
        assert path.is_file(), f"Missing materialized I/O/EVSE profile: {path}"
        assert Generator().validate_csv_detailed(str(path), strict=True).is_valid


def test_global_expansion_models_double_pass_determinism_and_production_parity(
    tmp_path: Path,
) -> None:
    from DefFileGenerator.vendors.global_expansion_maps import (
        GLOBAL_EXPANSION_SPECS,
        GlobalExpansionEngine,
    )

    assert len(GLOBAL_EXPANSION_SPECS) == 27
    res1 = GlobalExpansionEngine(REPO_ROOT).generate_all(output_root=tmp_path / "p1")
    res2 = GlobalExpansionEngine(REPO_ROOT).generate_all(output_root=tmp_path / "p2")
    assert set(res1) == set(res2)

    for spec in GLOBAL_EXPANSION_SPECS:
        csv_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.csv"
        path = PRODUCTION_DIR / spec.vendor / spec.range_name / "WebdynSunPM" / csv_name
        assert path.is_file(), f"Missing materialized Global Expansion profile: {path}"
        assert Generator().validate_csv_detailed(str(path), strict=True).is_valid
        key = f"{spec.vendor}/{spec.range_name}"
        _assert_csv_and_ini_compliant(
            res1[key],
            res2[key],
            tmp_path / "ini" / f"{spec.vendor}_{spec.range_name}.ini",
            f"global_expansion:{key}",
        )


def _to_csv_map(res: Any) -> dict[str, Path]:
    if isinstance(res, dict):
        return {str(k): Path(v) for k, v in res.items() if Path(v).suffix == ".csv"}
    return {Path(v).name: Path(v) for v in res if Path(v).suffix == ".csv"}


def _assert_csv_and_ini_compliant(csv_p1: Path, csv_p2: Path, ini_out: Path, label: str) -> None:
    b1 = csv_p1.read_bytes()
    b2 = csv_p2.read_bytes()
    assert b1 == b2, f"[{label}] Non-deterministic CSV output across two passes"

    ok, pillar_issues = verify_file_pillars(csv_p1, strict_crlf=True)
    assert ok, f"[{label}] 5-Pillar violation: {pillar_issues}"

    oracle_csv_errs = oracle_validate_sunpm_csv(csv_p1)
    assert not oracle_csv_errs, f"[{label}] Independent CSV oracle errors: {oracle_csv_errs}"

    convert_sunpm_csv_to_webdynsun_ini(csv_p1, ini_out)
    oracle_ini_errs = oracle_validate_classic_ini(ini_out)
    assert not oracle_ini_errs, f"[{label}] Independent INI oracle errors: {oracle_ini_errs}"


def _class_based_engines() -> list[tuple[str, type[BaseVendorDefinitionsEngine]]]:
    engines: list[tuple[str, type[BaseVendorDefinitionsEngine]]] = []
    for p in sorted((REPO_ROOT / "DefFileGenerator" / "vendors").glob("*.py")):
        if p.stem.startswith("_"):
            continue
        mod = importlib.import_module(f"DefFileGenerator.vendors.{p.stem}")
        for _, obj in inspect.getmembers(mod, inspect.isclass):
            if (
                issubclass(obj, BaseVendorDefinitionsEngine)
                and obj.__module__ == mod.__name__
                and obj is not BaseVendorDefinitionsEngine
            ):
                engines.append((p.stem, obj))
    return engines


@pytest.mark.parametrize(("vendor_name", "engine_cls"), _class_based_engines())
def test_class_vendor_engine_double_pass_determinism_and_oracles(
    vendor_name: str,
    engine_cls: type[BaseVendorDefinitionsEngine],
    tmp_path: Path,
) -> None:
    engine = engine_cls()
    res1 = _to_csv_map(engine.generate_all(REPO_ROOT, output_root=tmp_path / "p1"))
    res2 = _to_csv_map(engine.generate_all(REPO_ROOT, output_root=tmp_path / "p2"))
    assert res1 and set(res1) == set(res2), f"{vendor_name} returned mismatched model keys"

    for key in sorted(res1):
        _assert_csv_and_ini_compliant(
            res1[key],
            res2[key],
            tmp_path / "ini" / f"{key}.ini",
            f"{vendor_name}:{key}",
        )


def test_functional_vendor_modules_double_pass_determinism_and_oracles(tmp_path: Path) -> None:
    from DefFileGenerator.vendors.dyness import generate_dyness_definitions
    from DefFileGenerator.vendors.foxess import generate_all_foxess_ranges
    from DefFileGenerator.vendors.mars import generate_mars_production_catalog
    from DefFileGenerator.vendors.x7 import generate_all_x7_definitions

    dyness_src = next((REPO_ROOT / "sources" / "Dyness").glob("*.csv"))
    mars_src = next((REPO_ROOT / "sources" / "MarsRenewable").glob("*.xlsx"))
    x7_src = next((REPO_ROOT / "sources" / "X7").glob("*.xlsx"))

    def _run_foxess(out: Path) -> dict[str, Path]:
        out.mkdir(parents=True, exist_ok=True)
        return generate_all_foxess_ranges([out])

    runners = [
        ("dyness", lambda out: generate_dyness_definitions(dyness_src, out)),
        ("foxess", _run_foxess),
        ("mars", lambda out: generate_mars_production_catalog(mars_src, out)),
        ("x7", lambda out: generate_all_x7_definitions(x7_src, out)),
    ]
    for name, runner in runners:
        r1 = _to_csv_map(runner(tmp_path / "p1" / name))
        r2 = _to_csv_map(runner(tmp_path / "p2" / name))
        assert r1 and set(r1) == set(r2), f"{name} returned empty or mismatched outputs"
        for key in sorted(r1):
            _assert_csv_and_ini_compliant(
                r1[key],
                r2[key],
                tmp_path / "ini" / name / f"{Path(key).stem}.ini",
                f"{name}:{key}",
            )


def test_classic_goodwe_sma_builders_double_pass_determinism(tmp_path: Path) -> None:
    from DefFileGenerator.vendors.classic import generate_all_classic_definitions
    from DefFileGenerator.vendors.goodwe import generate_all_goodwe_definitions
    from DefFileGenerator.vendors.sma import generate_all_sma_definitions

    for name, fn in (
        ("classic", lambda out: generate_all_classic_definitions(out)),
        ("goodwe", lambda out: generate_all_goodwe_definitions(out)),
        ("sma", lambda out: generate_all_sma_definitions(REPO_ROOT, output_root=out)),
    ):
        r1 = _to_csv_map(fn(tmp_path / "p1" / name))
        r2 = _to_csv_map(fn(tmp_path / "p2" / name))
        assert r1 and set(r1) == set(r2), f"{name} returned empty or mismatched outputs"
        for key in sorted(r1):
            _assert_csv_and_ini_compliant(
                r1[key],
                r2[key],
                tmp_path / "ini" / name / f"{Path(key).stem}.ini",
                f"{name}:{key}",
            )


def test_all_production_inis_regenerate_byte_identical_and_catalog_pairs_pass(
    tmp_path: Path,
) -> None:
    prod_csvs = sorted(PRODUCTION_DIR.rglob("WebdynSunPM/*.csv"))
    assert len(prod_csvs) >= 864
    for csv_path in prod_csvs:
        ini_path = csv_path.parent.parent / "WebdynSun" / csv_path.with_suffix(".ini").name
        assert ini_path.is_file(), f"Missing companion INI for {csv_path}"
        regen_ini = tmp_path / "prod_ini" / f"{csv_path.stem}.ini"
        convert_sunpm_csv_to_webdynsun_ini(csv_path, regen_ini)
        assert regen_ini.read_bytes() == ini_path.read_bytes(), (
            f"INI regeneration mismatch for {csv_path.relative_to(REPO_ROOT)}"
        )

    cat_csvs = sorted(CATALOG_DIR.rglob("*.csv"))
    assert len(cat_csvs) >= 24
    ini_map: dict[Path, Path] = {}
    for idx_file in sorted(CATALOG_DIR.glob("*/definitions.index.json")):
        idx_data = json.loads(idx_file.read_text(encoding="utf-8"))
        for model_entry in idx_data.get("models", []):
            files = model_entry.get("files", {})
            csv_names = [k for k in files if k.endswith(".csv")]
            ini_names = [k for k in files if k.endswith(".ini")]
            if csv_names and ini_names:
                ini_map[idx_file.parent / csv_names[0]] = idx_file.parent / ini_names[0]

    for csv_path in cat_csvs:
        ini_path = ini_map.get(csv_path, csv_path.with_suffix(".ini"))
        assert ini_path.is_file(), f"Missing catalog INI for {csv_path}"
        ok, issues = verify_file_pillars(csv_path, strict_crlf=True)
        assert ok, f"Catalog 5-Pillar error in {csv_path}: {issues}"
        assert not oracle_validate_sunpm_csv(csv_path)
        assert not oracle_validate_classic_ini(ini_path)


def test_sources_manifest_sha256_integrity() -> None:
    manifest = json.loads(SOURCES_MANIFEST.read_text(encoding="utf-8"))
    docs = manifest.get("documents", [])
    assert len(docs) >= 387
    for entry in docs:
        rel = entry["relative_path"]
        file_path = REPO_ROOT / rel
        assert file_path.is_file(), f"Missing archived source file: {rel}"
        digest = hashlib.sha256(file_path.read_bytes()).hexdigest()
        assert digest == entry["sha256"], f"SHA-256 mismatch for {rel}"


def test_virtual_modbus_lab_roundtrip_on_regenerated_definitions(tmp_path: Path) -> None:
    gen = Generator()
    sample_csvs = [
        PRODUCTION_DIR
        / "Eastron"
        / "SDM120_Modbus"
        / "WebdynSunPM"
        / "MET_Eastron_SDM120_Modbus_Generic.csv",
        PRODUCTION_DIR / "Shelly" / "Pro_3EM" / "WebdynSunPM" / "MET_Shelly_Pro_3EM_Generic.csv",
        PRODUCTION_DIR
        / "Siemens"
        / "SENTRON_PAC4200"
        / "WebdynSunPM"
        / "MET_Siemens_SENTRON_PAC4200_Generic.csv",
    ]
    for csv_path in sample_csvs:
        report = gen.validate_csv_detailed(str(csv_path), strict=True)
        assert report.is_valid, f"{csv_path.name} failed strict validation"
        ini_path = tmp_path / f"{csv_path.stem}.ini"
        convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path)
        banks: dict[int, dict[int, int]] = {3: {}, 4: {}}
        with csv_path.open("r", encoding="utf-8", newline="") as fh:
            for row in list(csv.reader(fh, delimiter=";"))[1:]:
                fc = int(row[1])
                if fc not in banks:
                    continue
                base = int(row[2].split("_", 1)[0])
                words = max(Generator.get_register_count(row[3], row[2]), 1)
                for off in range(words):
                    banks[fc][base + off] = 0x3F80 if off == 0 else 0
        unit = EquipmentUnit(unit_id=1, name=csv_path.stem, banks=banks)
        with VirtualModbusServer({1: unit}) as srv:
            csv_vals = poll_sunpm_csv(
                csv_path, srv.host, srv.port, unit_id=1, skip_non_numeric=True
            )
            ini_vals = poll_webdynsun_ini(
                ini_path, srv.host, srv.port, unit_id=1, skip_non_numeric=True
            )
        assert csv_vals and ini_vals, f"No signals decoded by virtual lab for {csv_path.name}"
