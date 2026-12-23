"""Tests for Wave 3 Solar, BESS & Hybrid certified definitions (AlphaESS & SMA)."""

from __future__ import annotations

from pathlib import Path

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.vendors.solar_bess_maps import (
    SOLAR_BESS_SPECS,
    SolarBessEngine,
    extract_profile_points,
)

REPO_ROOT = Path(__file__).resolve().parents[1]


def test_solar_bess_anchor_registers_match_primary_sources() -> None:
    by_key = {f"{s.vendor}/{s.range_name}": s for s in SOLAR_BESS_SPECS}

    alpha_pts = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["AlphaESS/SMILE_T30"])
    }
    assert len(alpha_pts) >= 40
    assert alpha_pts[(3, 0x0101)].dtype == "I16"
    assert alpha_pts[(3, 0x0101)].gain == 0.1
    assert alpha_pts[(3, 0x0102)].dtype == "U16"
    assert alpha_pts[(3, 0x0102)].tag == "SOC"

    sma_pts = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["SMA/SB_nn00TL_21"])
    }
    assert len(sma_pts) >= 150
    assert sma_pts[(3, 30513)].dtype == "U64"
    assert sma_pts[(3, 30513)].size == 4


def test_solar_bess_double_pass_determinism(tmp_path: Path) -> None:
    d1 = tmp_path / "pass1"
    d2 = tmp_path / "pass2"
    res1 = SolarBessEngine(REPO_ROOT).generate_all(output_root=d1)
    res2 = SolarBessEngine(REPO_ROOT).generate_all(output_root=d2)
    assert set(res1) == set(res2)
    assert len(res1) == 18
    gen = Generator()
    for key in res1:
        assert res1[key].read_bytes() == res2[key].read_bytes()
        assert gen.validate_csv_detailed(str(res1[key]), strict=True).is_valid
