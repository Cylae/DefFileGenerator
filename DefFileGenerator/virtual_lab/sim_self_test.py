"""Deterministic self-test for the virtual Modbus lab."""

from __future__ import annotations

import math
import tempfile
from pathlib import Path
from typing import Any

from DefFileGenerator.virtual_lab.definition_pollers import poll_sunpm_csv, poll_webdynsun_ini
from DefFileGenerator.virtual_lab.sim_server import VirtualModbusServer, build_default_lab_units


def _assert_close(actual: float | str, expected: float, label: str, tol: float = 1e-3) -> None:
    if (
        not isinstance(actual, (int, float))
        or not math.isfinite(actual)
        or abs(actual - expected) > tol
    ):
        raise AssertionError(f"{label}: expected {expected}, got {actual!r}")


def run_self_test() -> dict[str, Any]:
    """Run closed-loop CSV and INI verification against all three simulated equipment units."""
    from DefFileGenerator.def_gen import GeneratorConfig, run_generator
    from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

    with (
        tempfile.TemporaryDirectory(prefix="dfg_vlab_") as tmp_dir,
        VirtualModbusServer(build_default_lab_units()) as server,
    ):
        tmp = Path(tmp_dir)
        inv_csv = tmp / "inverter.csv"
        inv_rows = [
            {
                "RegisterType": "3",
                "Address": "40001",
                "Type": "U16",
                "Name": "STATUS",
                "Tag": "STATUS",
                "Factor": "1",
                "Offset": "0",
                "Unit": "",
                "Action": "4",
            },
            {
                "RegisterType": "3",
                "Address": "40002",
                "Type": "F32",
                "Name": "P_AC",
                "Tag": "P_AC",
                "Factor": "1",
                "Offset": "0",
                "Unit": "W",
                "Action": "4",
            },
            {
                "RegisterType": "3",
                "Address": "40004",
                "Type": "U64",
                "Name": "E_TOT",
                "Tag": "E_TOT",
                "Factor": "1",
                "Offset": "0",
                "Unit": "Wh",
                "Action": "4",
            },
        ]
        if not run_generator(
            GeneratorConfig(
                output=str(inv_csv),
                manufacturer="VirtualLab",
                model="Inverter",
                category="Inverter",
                strict_validation=True,
            ),
            inv_rows,
        ):
            raise RuntimeError("Failed to generate inverter CSV")

        inv_values = poll_sunpm_csv(inv_csv, server.host, server.port, unit_id=1)
        _assert_close(inv_values["STATUS"], 2.0, "Inverter.STATUS")
        _assert_close(inv_values["P_AC"], 12345.5, "Inverter.P_AC")
        _assert_close(inv_values["E_TOT"], 4295098371.0, "Inverter.E_TOT")

        inv_ini = tmp / "inverter.ini"
        ok, issues = convert_sunpm_csv_to_webdynsun_ini(inv_csv, inv_ini, split_64bit=True)
        if not ok:
            raise RuntimeError(f"Failed to convert inverter INI: {issues}")
        ini_values = poll_webdynsun_ini(inv_ini, server.host, server.port, unit_id=1)
        _assert_close(ini_values["STATUS"], 2.0, "INI.STATUS")
        _assert_close(ini_values["P_AC"], 12345.5, "INI.P_AC")
        _assert_close(ini_values["E_TOT"], 4295098371.0, "INI.E_TOT")

        meter_csv = tmp / "meter.csv"
        meter_rows = [
            {
                "RegisterType": "3",
                "Address": "101",
                "Type": "I16",
                "Name": "V_SF",
                "Tag": "V_SF",
                "Factor": "1",
                "Offset": "0",
                "Unit": "",
                "Action": "4",
            },
            {
                "RegisterType": "3",
                "Address": "102",
                "Type": "F32",
                "Name": "Voltage_F32",
                "Tag": "Voltage_F32",
                "Factor": "1",
                "Offset": "0",
                "Unit": "V",
                "Action": "4",
            },
            {
                "RegisterType": "3",
                "Address": "104",
                "Type": "U16",
                "Name": "Voltage_Scaled",
                "Tag": "Voltage_Scaled",
                "Factor": "0.01",
                "Offset": "0",
                "Unit": "V",
                "Action": "4",
            },
        ]
        if not run_generator(
            GeneratorConfig(
                output=str(meter_csv),
                manufacturer="VirtualLab",
                model="Meter",
                category="Meter",
                address_offset=-1,
                strict_validation=True,
            ),
            meter_rows,
        ):
            raise RuntimeError("Failed to generate meter CSV")

        meter_values = poll_sunpm_csv(meter_csv, server.host, server.port, unit_id=2)
        _assert_close(meter_values["V_SF"], -2.0, "Meter.V_SF")
        _assert_close(meter_values["Voltage_F32"], 230.25, "Meter.Voltage_F32")
        _assert_close(meter_values["Voltage_Scaled"], 230.25, "Meter.Voltage_Scaled")

        bess_csv = tmp / "bess.csv"
        bess_rows = [
            {
                "RegisterType": "4",
                "Address": str(1000 + idx),
                "Type": "U16",
                "Name": f"Cell_V_{idx + 1:03d}",
                "Tag": f"CELL_V_{idx + 1:03d}",
                "Factor": "0.001",
                "Offset": "0",
                "Unit": "V",
                "Action": "4",
            }
            for idx in range(260)
        ] + [
            {
                "RegisterType": "4",
                "Address": str(2000 + idx),
                "Type": "U16",
                "Name": f"Cell_T_{idx + 1:02d}",
                "Tag": f"CELL_T_{idx + 1:02d}",
                "Factor": "1",
                "Offset": "-40",
                "Unit": "degC",
                "Action": "4",
            }
            for idx in range(80)
        ]
        if not run_generator(
            GeneratorConfig(
                output=str(bess_csv),
                manufacturer="VirtualLab",
                model="FlagshipBESS",
                category="Battery",
                strict_validation=True,
            ),
            bess_rows,
        ):
            raise RuntimeError("Failed to generate BESS CSV")

        bess_values = poll_sunpm_csv(bess_csv, server.host, server.port, unit_id=3)
        if len(bess_values) != 340:
            raise AssertionError(f"Expected 340 BESS signals, got {len(bess_values)}")
        for idx in range(260):
            expected_v = (3200 + (idx % 15) * 10) * 0.001
            _assert_close(bess_values[f"Cell_V_{idx + 1:03d}"], expected_v, f"Cell_V_{idx + 1}")
        for idx in range(80):
            expected_t = float(60 + (idx % 25) - 40)
            _assert_close(bess_values[f"Cell_T_{idx + 1:02d}"], expected_t, f"Cell_T_{idx + 1}")

    return {"status": "PASS", "units": 3, "signals_verified": 346}
