"""Tests for Wave 5 VFD, Drive, Ventilation & Chint CPS definitions."""

from __future__ import annotations

from pathlib import Path

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.vendors.drives_pumps_maps import (
    DRIVE_SPECS,
    DrivesPumpsEngine,
    extract_profile_points,
)

REPO_ROOT = Path(__file__).resolve().parents[1]


def test_drives_pumps_anchor_registers_match_primary_sources() -> None:
    by_key = {f"{s.vendor}/{s.range_name}": s for s in DRIVE_SPECS}

    dan_pts = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["Danfoss/VLT_FC_Series"])
    }
    assert dan_pts[(3, 2810)].dtype == "U16"
    assert dan_pts[(3, 16139)].dtype == "U32"

    abb_pts = {
        (p.fc, p.address): p for p in extract_profile_points(REPO_ROOT, by_key["ABB/ACS580_Drive"])
    }
    assert abb_pts[(3, 0)].dtype == "U16"
    assert abb_pts[(3, 3)].dtype == "U16"

    mits_pts = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["MitsubishiElectric/FR_E800_VFD"])
    }
    assert mits_pts[(3, 200)].gain == 0.01

    save_pts = {
        (p.fc, p.address): p
        for p in extract_profile_points(REPO_ROOT, by_key["Systemair/SAVE_Classic_Ventilation"])
    }
    assert len(save_pts) >= 120
    assert (4, 12111) in save_pts

    chint_pts = {
        (p.fc, p.address): p for p in extract_profile_points(REPO_ROOT, by_key["Chint/CPS_50_60K"])
    }
    assert len(chint_pts) >= 40


def test_drives_pumps_double_pass_determinism(tmp_path: Path) -> None:
    d1 = tmp_path / "pass1"
    d2 = tmp_path / "pass2"
    res1 = DrivesPumpsEngine(REPO_ROOT).generate_all(output_root=d1)
    res2 = DrivesPumpsEngine(REPO_ROOT).generate_all(output_root=d2)
    assert set(res1) == set(res2)
    assert len(res1) == 7
    gen = Generator()
    for key in res1:
        assert res1[key].read_bytes() == res2[key].read_bytes()
        assert gen.validate_csv_detailed(str(res1[key]), strict=True).is_valid
