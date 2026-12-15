"""Closed-loop virtual Modbus TCP verification for generated CSV and INI files."""

from __future__ import annotations

from pathlib import Path

import pytest

from DefFileGenerator.def_gen import GeneratorConfig, run_generator
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.virtual_lab.modbus_sim import (
    EquipmentUnit,
    VirtualModbusServer,
    build_default_lab_units,
    decode_registers,
    encode_f32,
    encode_u32,
    main,
    poll_sunpm_csv,
    poll_webdynsun_ini,
    read_registers,
)
from DefFileGenerator.webdynsun_ini import (
    convert_sunpm_csv_to_webdynsun_ini,
    verify_webdynsun_ini,
)


def test_closed_loop_inverter_csv_and_split64_ini(tmp_path: Path) -> None:
    """Inverter SunPM CSV and split-64-bit Classic INI must decode exact simulated values."""
    csv_path = tmp_path / "INV_VirtualLab_Inverter.csv"
    ini_path = tmp_path / "INV_VirtualLab_Inverter.ini"
    rows = [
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
    assert run_generator(
        GeneratorConfig(
            output=str(csv_path),
            manufacturer="VirtualLab",
            model="Inverter",
            category="Inverter",
            strict_validation=True,
        ),
        rows,
    )
    ok_pillars, pillar_errors = verify_file_pillars(csv_path, strict_crlf=True)
    assert ok_pillars, pillar_errors

    ok_ini, ini_errors = convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path, split_64bit=True)
    assert ok_ini, ini_errors
    valid_ini, ini_issues = verify_webdynsun_ini(ini_path)
    assert valid_ini, ini_issues

    with VirtualModbusServer(build_default_lab_units()) as server:
        csv_values = poll_sunpm_csv(csv_path, server.host, server.port, unit_id=1)
        ini_values = poll_webdynsun_ini(ini_path, server.host, server.port, unit_id=1)

    for values in (csv_values, ini_values):
        assert values["STATUS"] == pytest.approx(2.0)
        assert values["P_AC"] == pytest.approx(12345.5)
        assert values["E_TOT"] == pytest.approx(4295098371.0)


def test_closed_loop_meter_address_offset_realignment(tmp_path: Path) -> None:
    """1-based meter docs realigned with address_offset=-1 must match 0-based PDU banks."""
    csv_path = tmp_path / "meter.csv"
    rows = [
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
    assert run_generator(
        GeneratorConfig(
            output=str(csv_path),
            manufacturer="VirtualLab",
            model="Meter",
            category="Meter",
            address_offset=-1,
            strict_validation=True,
        ),
        rows,
    )
    with VirtualModbusServer(build_default_lab_units()) as server:
        values = poll_sunpm_csv(csv_path, server.host, server.port, unit_id=2)

    assert values["V_SF"] == pytest.approx(-2.0)
    assert values["Voltage_F32"] == pytest.approx(230.25)
    assert values["Voltage_Scaled"] == pytest.approx(230.25)


def test_closed_loop_bess_260_cells_and_80_temps(tmp_path: Path) -> None:
    """Flagship BESS profile with 260 voltages and 80 offset temperatures polls end-to-end."""
    csv_path = tmp_path / "bess.csv"
    rows = [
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
    assert run_generator(
        GeneratorConfig(
            output=str(csv_path),
            manufacturer="VirtualLab",
            model="FlagshipBESS",
            category="Battery",
            strict_validation=True,
        ),
        rows,
    )
    with VirtualModbusServer(build_default_lab_units()) as server:
        values = poll_sunpm_csv(csv_path, server.host, server.port, unit_id=3)
        chunked = read_registers(server.host, server.port, 3, 4, 1000, 260)

    assert len(values) == 340
    assert len(chunked) == 260
    assert values["Cell_V_001"] == pytest.approx(3.2)
    assert values["Cell_V_260"] == pytest.approx((3200 + (259 % 15) * 10) * 0.001)
    assert values["Cell_T_01"] == pytest.approx(20.0)
    assert values["Cell_T_80"] == pytest.approx(float(60 + (79 % 25) - 40))


def test_word_swap_decoding_and_unmapped_register_exception() -> None:
    """Verify word-swapped decoding and Illegal Data Address exception on unmapped ranges."""
    u32_words = encode_u32(0x11223344)
    assert decode_registers([u32_words[1], u32_words[0]], "U32_W") == pytest.approx(
        float(0x11223344)
    )
    f32_words = encode_f32(-12.5)
    assert decode_registers([f32_words[1], f32_words[0]], "F32_W") == pytest.approx(-12.5)

    unit = EquipmentUnit(unit_id=9, name="SparseUnit")
    unit.set_words(3, 10, [42])
    with VirtualModbusServer({9: unit}) as server:
        assert read_registers(server.host, server.port, 9, 3, 10, 1) == [42]
        with pytest.raises(RuntimeError, match="code=2"):
            read_registers(server.host, server.port, 9, 3, 999, 1)


def test_virtual_lab_cli_self_test(capsys: pytest.CaptureFixture[str]) -> None:
    """CLI --self-test entrypoint must exit 0 and emit JSON PASS summary."""
    rc = main(["--self-test"])
    assert rc == 0
    captured = capsys.readouterr()
    assert '"status": "PASS"' in captured.out
