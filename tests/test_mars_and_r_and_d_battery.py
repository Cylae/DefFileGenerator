"""
Comprehensive validation battery for Mars Renewable Local Controller V7.0
and R&D production definition files (INV_HUAWEI_V4 reference benchmark).
"""

import glob
import os
from pathlib import Path

import pytest

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import find_definition_file
from DefFileGenerator.vendors.mars import CANONICAL_MARS_RANGES, validate_mars_catalog

WORKSPACE_DIR = Path(__file__).resolve().parents[1]
BIBLE_DIR = os.environ.get("DEFFILEGEN_RD_BIBLE_DIR", "")
HUAWEI_REF = os.path.join(BIBLE_DIR, "INV", "HUAWEI", "INV_HUAWEI_V4.csv") if BIBLE_DIR else ""


def test_huawei_v4_reference_conformance():
    """Verify that the benchmark reference file INV_HUAWEI_V4.csv validates flawlessly."""
    if not HUAWEI_REF or not os.path.exists(HUAWEI_REF):
        pytest.skip("Optional DEFFILEGEN_RD_BIBLE_DIR reference directory not configured")

    gen = Generator()
    report = gen.validate_csv_detailed(HUAWEI_REF, strict=True)
    assert report.is_valid, f"Huawei V4 reference failed validation: {report.issues}"
    assert report.register_count == 322
    assert report.stats["errors"] == 0
    assert report.stats["warnings"] == 0


def _get_target_csv(filename: str) -> str:
    path = find_definition_file(WORKSPACE_DIR / "production", filename)
    if path.is_file():
        return str(path)
    return str(WORKSPACE_DIR / filename)


def test_mars_catalog_layout_and_unit1_strict_validation():
    """Verify MarsRenewable canonical 8-range layout and Unit1 single-device superset."""
    assert len(CANONICAL_MARS_RANGES) == 8
    assert validate_mars_catalog(WORKSPACE_DIR / "production") == []

    target_csv = _get_target_csv("BAT_MarsRenewable_LocalController_Unit1_Generic.csv")
    assert os.path.exists(target_csv), f"Production definition missing at {target_csv}"

    gen = Generator()
    report = gen.validate_csv_detailed(target_csv, strict=True, strict_overlap=True)
    assert report.is_valid, (
        f"MarsRenewable LocalController_Unit1 failed validation: {[i.message for i in report.issues]}"
    )
    assert report.register_count == 174, f"Expected 174 registers, got {report.register_count}"
    assert report.stats["errors"] == 0

    with open(target_csv, encoding="utf-8-sig") as f:
        header_line = f.readline().rstrip("\r\n").split(";")
        assert len(header_line) == 11, f"Expected 11 columns in header, got {len(header_line)}"
        assert header_line[0] == "Modbus"
        assert header_line[1] == "Battery"
        assert header_line[2] == "MarsRenewable"

        for line in f:
            if not line.strip():
                continue
            row = line.rstrip("\r\n").split(";")
            assert len(row) == 11, f"Data row must have 11 columns, got {len(row)}: {row}"
            coef_a = float(row[7])
            coef_b = float(row[8])
            assert f"{coef_a:.6f}" == row[7], f"CoefA not formatted to 6 decimals: {row[7]}"
            assert f"{coef_b:.6f}" == row[8], f"CoefB not formatted to 6 decimals: {row[8]}"
            if row[3] == "F32":
                assert row[7] == "1.000000"


def test_mars_local_controller_ems_slave247():
    """Verify COM_MarsRenewable_LocalController_EMS_Generic.csv passes strict validation."""
    target_csv = _get_target_csv("COM_MarsRenewable_LocalController_EMS_Generic.csv")
    assert os.path.exists(target_csv), f"File missing: {target_csv}"

    gen = Generator()
    report = gen.validate_csv_detailed(target_csv, strict=True, strict_overlap=True)
    assert report.is_valid, f"EMS Generic failed validation: {report.issues}"
    assert report.register_count == 12

    with open(target_csv, encoding="utf-8-sig") as f:
        rows = [line.strip().split(";") for line in f if line.strip()][1:]
        act1_writes = [r for r in rows if r[1] == "3" and r[10] == "1"]
        assert len(act1_writes) == 6
        cmd_abs = next(r for r in rows if r[6] == "CMD_P_AC_SET_ABS")
        assert cmd_abs[2] == "4"
        assert cmd_abs[10] == "1"


def test_mars_local_controller_subsystems_strict_validation():
    """Verify Rack/Cell, PCS_Bank, PV, Meter, LiquidCooling, and AirCooling canonical files."""
    expected_counts = {
        "BAT_MarsRenewable_LocalController_Rack_Cell_Generic.csv": 35,
        "BAT_MarsRenewable_LocalController_PCS_Bank_Generic.csv": 80,
        "INV_MarsRenewable_LocalController_PV_Generic.csv": 49,
        "MET_MarsRenewable_LocalController_Meter_Generic.csv": 11,
        "OTH_MarsRenewable_LocalController_LiquidCooling_Generic.csv": 18,
        "OTH_MarsRenewable_LocalController_AirCooling_Generic.csv": 16,
    }
    gen = Generator()
    for fname, count in expected_counts.items():
        target_csv = _get_target_csv(fname)
        assert os.path.exists(target_csv), f"File missing: {target_csv}"
        report = gen.validate_csv_detailed(target_csv, strict=True, strict_overlap=True)
        assert report.is_valid, f"{fname} failed validation: {report.issues}"
        assert report.register_count == count


def test_all_134_r_and_d_bible_definitions():
    """Verify 100% of the 134 production definition files in the R&D Bible pass validation."""
    if not os.path.isdir(BIBLE_DIR):
        pytest.skip(f"R&D Bible directory not found at {BIBLE_DIR}")

    csv_files = glob.glob(os.path.join(BIBLE_DIR, "**", "*.csv"), recursive=True)
    assert len(csv_files) >= 130, f"Expected ~134 bible files, found {len(csv_files)}"

    gen = Generator()
    failed = []
    for f in csv_files:
        report = gen.validate_csv_detailed(f, strict=False)
        if not report.is_valid:
            errors = [i.message for i in report.issues if i.severity == "ERROR"]
            failed.append((os.path.basename(f), errors))

    assert len(failed) == 0, f"{len(failed)} files failed in R&D Bible: {failed}"
