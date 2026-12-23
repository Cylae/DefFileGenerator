"""Tests for Wave 4 Energy, Thermal & Power Quality meter definitions."""

from __future__ import annotations

from pathlib import Path

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.vendors.meters_pq_maps import (
    METER_SPECS,
    MetersPqEngine,
    extract_profile_points,
)

REPO_ROOT = Path(__file__).resolve().parents[1]


def test_meters_pq_anchor_registers_match_primary_sources() -> None:
    by_key = {f"{s.vendor}/{s.range_name}": s for s in METER_SPECS}

    orno_pts = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["ORNO/OR_WE_514_515"])
    }
    assert len(orno_pts) >= 20
    assert orno_pts[(3, 0x130)].gain == 0.01

    kam_pts = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["Kamstrup/MULTICAL_403_603_803"])
    }
    assert len(kam_pts) >= 40
    assert kam_pts[(3, 0x0030)].dtype == "F32"

    hager_pts = {
        (p.fc, p.address): p for p in extract_profile_points(REPO_ROOT, by_key["Hager/ECR380D_3P"])
    }
    assert len(hager_pts) >= 40
    assert hager_pts[(3, 45056)].gain == 0.01

    em375_pts = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["PhoenixContact/EEM_EM375"])
    }
    assert len(em375_pts) >= 40
    assert em375_pts[(3, 50514)].dtype == "U32"

    shelly_pts = {
        (p.fc, p.address): p for p in extract_profile_points(REPO_ROOT, by_key["Shelly/Pro_Switch"])
    }
    assert len(shelly_pts) == 12
    assert shelly_pts[(4, 33001)].dtype == "F32"

    diris_pts = {
        (p.fc, p.address): p for p in extract_profile_points(REPO_ROOT, by_key["Socomec/DIRIS_A40"])
    }
    assert len(diris_pts) >= 80


def test_meters_pq_double_pass_determinism(tmp_path: Path) -> None:
    d1 = tmp_path / "pass1"
    d2 = tmp_path / "pass2"
    res1 = MetersPqEngine(REPO_ROOT).generate_all(output_root=d1)
    res2 = MetersPqEngine(REPO_ROOT).generate_all(output_root=d2)
    assert set(res1) == set(res2)
    assert len(res1) == 15
    gen = Generator()
    for key in res1:
        assert res1[key].read_bytes() == res2[key].read_bytes()
        assert gen.validate_csv_detailed(str(res1[key]), strict=True).is_valid
