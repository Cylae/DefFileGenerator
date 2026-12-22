"""Regression & Virtual Modbus Lab suite for web-sourced catalog additions and enrichments."""

from __future__ import annotations

import csv
import hashlib
import json
from pathlib import Path

import pytest

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.production_governor import verify_file_pillars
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
SOURCES_MANIFEST = REPO_ROOT / "sources" / "MANIFEST.json"

WEB_SOURCED_DEFINITIONS: list[tuple[str, str, str, int, str]] = [
    (
        "Shelly",
        "Pro_3EM",
        "MET_Shelly_Pro_3EM_Generic.csv",
        69,
        "sources/Shelly/Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html",
    ),
    (
        "Shelly",
        "Pro_EM_50",
        "MET_Shelly_Pro_EM_50_Generic.csv",
        39,
        "sources/Shelly/Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html",
    ),
    (
        "Eastron",
        "SDM230_Modbus",
        "MET_Eastron_SDM230_Modbus_Generic.csv",
        27,
        "sources/Eastron/Eastron_SDM230_Modbus_Protocol.pdf",
    ),
    (
        "Eastron",
        "SDM72D_M",
        "MET_Eastron_SDM72D_M_Generic.csv",
        40,
        "sources/Eastron/Eastron_SDM72D_M_Modbus_Protocol.pdf",
    ),
    (
        "Lovato",
        "DMG_Series",
        "MET_Lovato_DMG_Series_Generic.csv",
        35,
        "sources/Lovato/Lovato_DMG_Series_Modbus_I317.pdf",
    ),
    (
        "Lambrecht",
        "uSonic_Modbus",
        "SEN_Lambrecht_uSonic_Modbus_Generic.csv",
        11,
        "sources/Lambrecht/Lambrecht_uSonic_Modbus_Manual.pdf",
    ),
    (
        "Moxa",
        "ioLogik_E1242",
        "OTH_Moxa_ioLogik_E1242_Generic.csv",
        29,
        "sources/Moxa/Moxa_ioLogik_E1200_User_Manual.pdf",
    ),
    (
        "Teltonika",
        "RUTX11",
        "COM_Teltonika_RUTX11_Generic.csv",
        17,
        "sources/Teltonika/Teltonika_RUTX11_Monitoring_via_Modbus.html",
    ),
]


@pytest.mark.parametrize(
    ("mfg", "rng", "csv_name", "expected_rows", "source_rel"),
    WEB_SOURCED_DEFINITIONS,
)
def test_web_sourced_definition_compliance_versions_and_source(
    mfg: str,
    rng: str,
    csv_name: str,
    expected_rows: int,
    source_rel: str,
    tmp_path: Path,
) -> None:
    rng_dir = PRODUCTION_DIR / mfg / rng
    csv_path = rng_dir / "WebdynSunPM" / csv_name
    ini_path = rng_dir / "WebdynSun" / Path(csv_name).with_suffix(".ini").name
    versions_path = rng_dir / "VERSIONS.json"

    assert csv_path.is_file(), f"Missing CSV: {csv_path}"
    assert ini_path.is_file(), f"Missing INI: {ini_path}"
    assert versions_path.is_file(), f"Missing VERSIONS.json: {versions_path}"

    ok, issues = verify_file_pillars(csv_path, strict_crlf=True)
    assert ok, f"5-Pillar violation for {csv_name}: {issues}"
    assert not oracle_validate_sunpm_csv(csv_path)
    assert not oracle_validate_classic_ini(ini_path)

    report = Generator().validate_csv_detailed(str(csv_path), strict=True)
    assert report.is_valid
    assert report.register_count == expected_rows

    regen_ini = tmp_path / ini_path.name
    convert_sunpm_csv_to_webdynsun_ini(csv_path, regen_ini)
    assert regen_ini.read_bytes() == ini_path.read_bytes()

    versions = json.loads(versions_path.read_text(encoding="utf-8"))
    files_meta = versions["files"]
    csv_key = f"WebdynSunPM/{csv_name}"
    ini_key = f"WebdynSun/{ini_path.name}"
    assert files_meta[csv_key]["sha256"] == hashlib.sha256(csv_path.read_bytes()).hexdigest()
    assert files_meta[ini_key]["sha256"] == hashlib.sha256(ini_path.read_bytes()).hexdigest()
    assert files_meta[csv_key]["register_count"] == expected_rows

    src_path = REPO_ROOT / source_rel
    assert src_path.is_file(), f"Missing archived source: {source_rel}"
    manifest = json.loads(SOURCES_MANIFEST.read_text(encoding="utf-8"))
    indexed = {doc["relative_path"]: doc["sha256"] for doc in manifest["documents"]}
    assert source_rel in indexed
    assert indexed[source_rel] == hashlib.sha256(src_path.read_bytes()).hexdigest()


@pytest.mark.parametrize(
    ("mfg", "rng", "csv_name", "_rows", "_src"),
    WEB_SOURCED_DEFINITIONS,
)
def test_web_sourced_definition_virtual_modbus_roundtrip(
    mfg: str,
    rng: str,
    csv_name: str,
    _rows: int,
    _src: str,
) -> None:
    rng_dir = PRODUCTION_DIR / mfg / rng
    csv_path = rng_dir / "WebdynSunPM" / csv_name
    ini_path = rng_dir / "WebdynSun" / Path(csv_name).with_suffix(".ini").name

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
        csv_vals = poll_sunpm_csv(csv_path, srv.host, srv.port, unit_id=1, skip_non_numeric=True)
        ini_vals = poll_webdynsun_ini(
            ini_path, srv.host, srv.port, unit_id=1, skip_non_numeric=True
        )
    assert csv_vals and ini_vals
