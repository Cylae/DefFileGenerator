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


def test_mars_local_controller_slave1_strict_validation():
    """Verify MarsEnergy LocalController_AllInOne passes strict validation with 0 errors and 0 overlaps."""
    target_csv = _get_target_csv("BAT_MarsEnergy_LocalController_AllInOne_Generic.csv")
    assert os.path.exists(target_csv), f"Production definition missing at {target_csv}"

    gen = Generator()
    report = gen.validate_csv_detailed(target_csv, strict=True, strict_overlap=True)
    assert report.is_valid, (
        f"Mars Local Controller AllInOne failed validation: {[i.message for i in report.issues]}"
    )
    assert report.register_count >= 10000, f"Expected >10000 registers, got {report.register_count}"
    assert report.stats["errors"] == 0

    # Verify header conformance (11 columns) and 6-decimal formatting
    with open(target_csv, encoding="utf-8-sig") as f:
        header_line = f.readline().rstrip("\r\n").split(";")
        assert len(header_line) == 11, f"Expected 11 columns in header, got {len(header_line)}"
        assert header_line[0] == "Modbus"
        assert header_line[1] in ("Battery", "BESS")
        assert header_line[2] == "MarsEnergy"

        for _ in range(50):
            row = f.readline().rstrip("\r\n").split(";")
            assert len(row) == 11, f"Data row must have 11 columns, got {len(row)}: {row}"
            coef_a = float(row[7])
            coef_b = float(row[8])
            assert f"{coef_a:.6f}" == row[7], f"CoefA not formatted to 6 decimals: {row[7]}"
            assert f"{coef_b:.6f}" == row[8], f"CoefB not formatted to 6 decimals: {row[8]}"


def test_mars_local_controller_ems_slave247():
    """Verify INV_MarsEnergy_LocalController_EMS_Generic.csv passes strict validation."""
    target_csv = _get_target_csv("INV_MarsEnergy_LocalController_EMS_Generic.csv")
    assert os.path.exists(target_csv), f"File missing: {target_csv}"

    gen = Generator()
    report = gen.validate_csv_detailed(target_csv, strict=True, strict_overlap=True)
    assert report.is_valid, f"EMS Generic failed validation: {report.issues}"
    assert report.register_count >= 12

    # Verify read/write command rows carry valid Webdyn action codes
    with open(target_csv, encoding="utf-8-sig") as f:
        rows = [line.strip().split(";") for line in f if line.strip()][1:]
        act1_writes = [r for r in rows if r[1] == "3" and r[10] == "1"]
        assert len(act1_writes) >= 2


def test_mars_local_controller_rack_slave_n():
    """Verify INV_MarsEnergy_LocalController_Rack_Cell_Generic.csv passes strict validation."""
    target_csv = _get_target_csv("INV_MarsEnergy_LocalController_Rack_Cell_Generic.csv")
    assert os.path.exists(target_csv), f"File missing: {target_csv}"

    gen = Generator()
    report = gen.validate_csv_detailed(target_csv, strict=True, strict_overlap=True)
    assert report.is_valid, f"Rack/Cell failed: {report.issues}"
    assert report.register_count >= 5000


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
