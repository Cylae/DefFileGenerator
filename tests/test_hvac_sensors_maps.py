"""Tests for Wave 5 certified HVAC, heat pump, and environmental sensor maps."""

from __future__ import annotations

from pathlib import Path

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.vendors.hvac_sensors_maps import (
    HVAC_PROFILE_SPECS,
    HvacSensorsEngine,
    extract_profile_points,
)

REPO_ROOT = Path(__file__).resolve().parents[1]


def test_hvac_sensors_anchor_registers_match_primary_manuals() -> None:
    by_key = {f"{s.vendor}/{s.range_name}": s for s in HVAC_PROFILE_SPECS}

    # Stiebel Eltron ISG: 1-based address 507 (Outside Temperature) -> 0-based 506, I16 * 0.1
    wpm_pts = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["StiebelEltron/ISG_WPM_HeatPump"])
    }
    assert len(wpm_pts) >= 300
    assert wpm_pts[(4, 506)].dtype == "I16"
    assert wpm_pts[(4, 506)].gain == 0.1
    assert wpm_pts[(4, 506)].tag == "TEMP_AMB"

    # NIBE S1155/S1255: Outdoor temperature (BT1) ID 1 FC04 s16 * 0.1
    nibe_pts = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["NIBE/S1155_S1255_HeatPump"])
    }
    assert len(nibe_pts) >= 50
    assert nibe_pts[(4, 1)].dtype == "I16"
    assert nibe_pts[(4, 1)].gain == 0.1

    # Systemair SAVECair: REG_SENSOR_OAT 3x12101 -> FC4 addr 12101, I16 * 0.1
    sys_pts = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["Systemair/SAVECair_Ventilation"])
    }
    assert len(sys_pts) >= 250
    assert sys_pts[(4, 12101)].dtype == "I16"
    assert sys_pts[(4, 12101)].gain == 0.1

    # E+E EE210 Float32: 0x19 (25) Temperature F32 CDAB
    ee_f32 = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["EE_Elektronik/EE210_Float32"])
    }
    assert len(ee_f32) == 9
    assert ee_f32[(3, 25)].dtype == "F32"
    assert ee_f32[(3, 25)].size == 2


def test_hvac_sensors_double_pass_determinism(tmp_path: Path) -> None:
    d1 = tmp_path / "pass1"
    d2 = tmp_path / "pass2"
    res1 = HvacSensorsEngine(REPO_ROOT).generate_all(output_root=d1)
    res2 = HvacSensorsEngine(REPO_ROOT).generate_all(output_root=d2)
    assert set(res1) == set(res2)
    gen = Generator()
    for key in res1:
        p1 = res1[key]
        p2 = res2[key]
        assert p1.read_bytes() == p2.read_bytes(), f"Non-deterministic CSV: {key}"
        assert gen.validate_csv_detailed(str(p1), strict=True).is_valid
