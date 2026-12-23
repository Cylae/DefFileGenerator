"""Tests for Wave 6 Industrial I/O, Gateways & EVSE definitions."""

from __future__ import annotations

from pathlib import Path

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.vendors.io_evse_ups_maps import (
    IO_EVSE_SPECS,
    IoEvseUpsEngine,
    extract_profile_points,
)

REPO_ROOT = Path(__file__).resolve().parents[1]


def test_io_evse_anchor_registers_match_primary_sources() -> None:
    by_key = {f"{s.vendor}/{s.range_name}": s for s in IO_EVSE_SPECS}

    ws_ai = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["Waveshare/Modbus_RTU_Analog_Input_8CH"])
    }
    assert len(ws_ai) >= 8
    assert (4, 0) in ws_ai

    rut956 = {
        (p.fc, p.address): p for p in extract_profile_points(REPO_ROOT, by_key["Teltonika/RUT956"])
    }
    assert len(rut956) >= 20
    assert rut956[(3, 1)].dtype == "U32"

    e1240 = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["Moxa/ioLogik_E1240"])
    }
    assert len(e1240) >= 8

    goe = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["go-e/go_eCharger_API_v2"])
    }
    assert len(goe) >= 15
    assert (3, 200) in goe

    ing = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["Ingeteam/Rapid_Fusion_EVSE"])
    }
    assert len(ing) >= 10


def test_io_evse_double_pass_determinism(tmp_path: Path) -> None:
    d1 = tmp_path / "pass1"
    d2 = tmp_path / "pass2"
    res1 = IoEvseUpsEngine(REPO_ROOT).generate_all(output_root=d1)
    res2 = IoEvseUpsEngine(REPO_ROOT).generate_all(output_root=d2)
    assert set(res1) == set(res2)
    assert len(res1) == 19
    gen = Generator()
    for key in res1:
        assert res1[key].read_bytes() == res2[key].read_bytes()
        assert gen.validate_csv_detailed(str(res1[key]), strict=True).is_valid
