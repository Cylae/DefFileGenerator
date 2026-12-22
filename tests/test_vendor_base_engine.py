"""Regression tests for shared BaseVendorDefinitionsEngine primitives."""

from __future__ import annotations

import importlib
from contextlib import contextmanager
from pathlib import Path
from unittest.mock import patch

import pytest

from DefFileGenerator.vendors._base import (
    BaseCategoryVendorEngine,
    BaseVendorDefinitionsEngine,
    ModbusRegisterDef,
)

VENDOR_MODULES = (
    "DefFileGenerator.vendors.abb",
    "DefFileGenerator.vendors.carlogavazzi",
    "DefFileGenerator.vendors.fronius",
    "DefFileGenerator.vendors.growatt",
    "DefFileGenerator.vendors.huawei",
    "DefFileGenerator.vendors.kaco",
    "DefFileGenerator.vendors.schneider",
    "DefFileGenerator.vendors.socomec",
    "DefFileGenerator.vendors.solaredge",
    "DefFileGenerator.vendors.solis",
    "DefFileGenerator.vendors.sungrow",
)


class _SampleCleanEngine(BaseCategoryVendorEngine):
    MANUFACTURER = "TestVendor"
    CLEAN_ROW_CELLS = True
    CLEAN_RESERVED_CELL = True


class _SampleRawEngine(BaseCategoryVendorEngine):
    MANUFACTURER = "TestVendor"


def test_all_vendor_engines_reexport_shared_modbus_register_def() -> None:
    """Every refactored vendor module must expose the exact shared ModbusRegisterDef."""
    for mod_name in VENDOR_MODULES:
        mod = importlib.import_module(mod_name)
        assert mod.ModbusRegisterDef is ModbusRegisterDef


def test_write_definition_file_enforces_crlf_utf8_no_bom_and_indexing(tmp_path: Path) -> None:
    """BaseCategoryVendorEngine writes strict 11-column CRLF UTF-8 without BOM."""
    dest = tmp_path / "INV_TestVendor_ModelA.csv"
    regs = [
        ModbusRegisterDef(
            "3", "40001", "U16", "0", "Grid;Voltage\nL1", "U_AC_1", "0.1", "0", "V", "4"
        ),
        ModbusRegisterDef("4", "30002", "I32", "", "Active Power", "P_AC", "1.0", "0", "W", "4"),
    ]
    _SampleCleanEngine.write_definition_file(dest, "Inverter", "ModelA", regs)

    raw = dest.read_bytes()
    assert not raw.startswith(b"\xef\xbb\xbf")
    assert raw.endswith(b"\r\n")
    assert b"\n" not in raw.replace(b"\r\n", b"")

    lines = raw.decode("utf-8").split("\r\n")[:-1]
    assert lines[0] == "Modbus;Inverter;TestVendor;ModelA;;;;;;;"
    assert lines[1] == "1;3;40001;U16;0;Grid - Voltage L1;U_AC_1;0.1;0;V;4"
    assert lines[2] == "2;4;30002;I32;;Active Power;P_AC;1.0;0;W;4"


def test_write_definition_file_preserves_existing_file_on_write_failure(tmp_path: Path) -> None:
    """Mid-write I/O errors must leave any existing valid output file untouched."""
    dest = tmp_path / "INV_TestVendor_Atomic.csv"
    sentinel = b"Modbus;Inverter;TestVendor;Old;;;;;;;\r\n"
    dest.write_bytes(sentinel)

    class _FailingWriter:
        def write(self, _data: str) -> int:
            raise OSError("Simulated disk failure")

    @contextmanager
    def _failing_staged(_target: str, encoding: str = "utf-8"):
        yield _FailingWriter()

    regs = [ModbusRegisterDef("3", "100", "U16", "", "Voltage", "U_AC", "1", "0", "V", "4")]
    with patch("DefFileGenerator.vendors._base.staged_text_output", _failing_staged):
        with pytest.raises(OSError, match="Simulated disk failure"):
            _SampleRawEngine.write_definition_file(dest, "Inverter", "New", regs)

    assert dest.read_bytes() == sentinel


def test_load_source_csv_sanitizes_cells_units_and_defaults(tmp_path: Path) -> None:
    """Shared CSV loader normalizes placeholder units, semicolons, and invalid numbers."""
    src = tmp_path / "source.csv"
    src.write_bytes(
        b"Modbus;Inverter;TestVendor;M1;;;;;;;\r\n"
        b'1;9;40005;U16;;"Line 1;Volts";;bad_a;bad_b;/;99\r\n'
        b"2;4;30010;F32;bit0;Temp;TEMP;0.100000;0.000000;C;1\r\n"
    )

    regs = BaseVendorDefinitionsEngine.load_source_csv(src)
    assert len(regs) == 2
    assert regs[0].fc == "3"
    assert regs[0].name == "Line 1 - Volts"
    assert regs[0].coef_a == "1.000000"
    assert regs[0].coef_b == "0.000000"
    assert regs[0].unit == ""
    assert regs[0].action == "4"
    assert regs[1].fc == "4"
    assert regs[1].coef_a == "0.100000"
    assert regs[1].unit == "C"
    assert regs[1].action == "1"


def test_load_source_csv_preserves_valid_actions_and_sanitizes_nan_inf(tmp_path: Path) -> None:
    """Action=8/10 survive intact, unsupported actions like 11 coerce to 4, and NaN/Inf fall back."""
    from DefFileGenerator.production_governor import verify_file_pillars

    src = tmp_path / "actions_and_nan.csv"
    src.write_bytes(
        b"Modbus;Inverter;TestVendor;M1;;;;;;;\r\n"
        b"1;3;40001;U16;;Counter;E_TOT;1.000000;0.000000;Wh;10\r\n"
        b"2;3;40002;U16;;Switch;STATE;NaN;Infinity;W;8\r\n"
        b"3;3;40003;U16;;Current;I_AC;1.000000;0.000000;A;11\r\n"
    )
    regs = BaseVendorDefinitionsEngine.load_source_csv(src)
    assert len(regs) == 3
    assert regs[0].action == "10"
    assert regs[1].action == "8"
    assert regs[1].coef_a == "1.000000"
    assert regs[1].coef_b == "0.000000"
    assert regs[2].action == "4"

    out = tmp_path / "INV_TestVendor_M1.csv"
    _SampleRawEngine.write_definition_file(out, "Inverter", "M1", regs)
    ok, issues = verify_file_pillars(out, strict_crlf=True)
    assert ok, f"Expected clean 5-pillar pass after action coercion, got: {issues}"


def test_vendor_base_engine_rejects_non_canonical_type(tmp_path):
    from DefFileGenerator.production_governor import verify_file_pillars

    bad_regs = [
        ModbusRegisterDef("3", "0", "FLOAT32", "", "Voltage", "U_AC", "1.0", "0.0", "V", "4")
    ]
    out = tmp_path / "INV_TestVendor_BadType.csv"
    _SampleRawEngine.write_definition_file(out, "Inverter", "BadType", bad_regs)
    ok, issues = verify_file_pillars(out, strict_crlf=True)
    assert not ok
    assert any("invalid Webdyn data type" in i for i in issues)
