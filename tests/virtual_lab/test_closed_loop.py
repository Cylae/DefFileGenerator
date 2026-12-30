"""Closed-loop virtual Modbus TCP verification for generated CSV, INI, and fault modes."""

from __future__ import annotations

import math
import struct
from pathlib import Path

import pytest

from DefFileGenerator.def_gen import GeneratorConfig, run_generator
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.virtual_lab.fault_injection import (
    FaultInjector,
    FaultMode,
    FaultRule,
    make_single_fault,
)
from DefFileGenerator.virtual_lab.modbus_sim import (
    EquipmentUnit,
    VirtualModbusServer,
    build_default_lab_units,
    build_unit_from_csv,
    decode_registers,
    decode_typed_value,
    encode_f32,
    encode_f64,
    encode_i16,
    encode_i32,
    encode_i64,
    encode_ip,
    encode_ipv6,
    encode_mac,
    encode_raw,
    encode_string,
    encode_u16,
    encode_u32,
    encode_u64,
    main,
    poll_sunpm_csv,
    poll_webdynsun_ini,
    read_coils,
    read_discrete_inputs,
    read_registers,
    verify_definition_loopback,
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


def test_fc01_coils_and_fc02_discrete_inputs_bit_packing(tmp_path: Path) -> None:
    """FC01 coils and FC02 discrete inputs pack/unpack bits per Modbus TCP ADU spec."""
    unit = EquipmentUnit(unit_id=5, name="DigitalIO")
    coil_pattern = [1, 0, 1, 1, 0, 0, 1, 0, 1, 1, 1, 0]
    di_pattern = [0, 1, 0, 1, 1, 1, 0, 1, 0, 0, 1]
    unit.set_bits(1, 0, coil_pattern)
    unit.set_coil(20, True)
    unit.set_bits(2, 100, di_pattern)
    unit.set_discrete_input(120, False)

    csv_path = tmp_path / "OTH_VirtualLab_DigitalIO.csv"
    ini_path = tmp_path / "OTH_VirtualLab_DigitalIO.ini"
    csv_lines = [
        "Modbus;Other;VirtualLab;DigitalIO;;;;;;;",
        "1;1;0_0_1;BITS;;Coil_0;;1.000000;0.000000;;4",
        "2;1;1_0_1;BITS;;Coil_1;;1.000000;0.000000;;4",
        "3;1;20;U16;;Coil_20;;1.000000;0.000000;;4",
        "4;2;100_0_1;BITS;;DI_100;;1.000000;0.000000;;4",
        "5;2;101_0_1;BITS;;DI_101;;1.000000;0.000000;;4",
        "6;2;120;U16;;DI_120;;1.000000;0.000000;;4",
    ]
    csv_path.write_bytes("\r\n".join(csv_lines).encode("utf-8") + b"\r\n")
    ok_ini, issues = convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path)
    assert ok_ini, issues

    with VirtualModbusServer({5: unit}) as server:
        assert read_coils(server.host, server.port, 5, 0, len(coil_pattern)) == coil_pattern
        assert read_coils(server.host, server.port, 5, 20, 1) == [1]
        assert read_discrete_inputs(server.host, server.port, 5, 100, len(di_pattern)) == di_pattern
        assert read_discrete_inputs(server.host, server.port, 5, 120, 1) == [0]

        csv_vals = poll_sunpm_csv(csv_path, server.host, server.port, unit_id=5)
        ini_vals = poll_webdynsun_ini(ini_path, server.host, server.port, unit_id=5)
        for vals in (csv_vals, ini_vals):
            assert vals["Coil_0"] == 1.0
            assert vals["Coil_1"] == 0.0
            assert vals["Coil_20"] == 1.0
            assert vals["DI_100"] == 0.0
            assert vals["DI_101"] == 1.0
            assert vals["DI_120"] == 0.0

        with pytest.raises(RuntimeError, match="code=2"):
            read_coils(server.host, server.port, 5, 500, 1)


def test_all_special_types_and_swaps_roundtrip(tmp_path: Path) -> None:
    """Verify STRING, STR<N>, RAW, IP, IPV6, MAC, BITS slices, U8/I8, and all _W/_B/_WB swaps."""
    # Direct encode/decode checks for non-numeric types
    assert decode_typed_value(encode_string("WEBDYN", 8), "STRING", byte_len=8) == "WEBDYN"
    assert decode_typed_value(encode_string("ABCDE", 5), "STR5", byte_len=5) == "ABCDE"
    assert decode_typed_value(encode_raw(b"\xde\xad\xbe\xef"), "RAW", byte_len=4) == "deadbeef"
    assert decode_typed_value(encode_ip("192.168.10.42"), "IP") == "192.168.10.42"
    assert decode_typed_value(encode_ipv6("2001:db8::42"), "IPV6") == "2001:db8::42"
    assert decode_typed_value(encode_mac("02:1a:2b:3c:4d:5e"), "MAC") == "02:1a:2b:3c:4d:5e"

    # Full-swap matrix across 16/32/64-bit types and multi-slice registers
    def _swap_words(words: list[int], suffix: str) -> list[int]:
        out = list(words)
        if "B" in suffix:
            out = [((w & 0xFF) << 8) | ((w >> 8) & 0xFF) for w in out]
        if "W" in suffix and len(out) >= 2:
            out = list(reversed(out))
        return out

    for suffix in ("", "W", "B", "WB"):
        assert decode_registers(
            _swap_words(encode_u16(0xBEEF), suffix), f"U16_{suffix}" if suffix else "U16"
        ) == pytest.approx(float(0xBEEF))
        assert decode_registers(
            _swap_words(encode_i16(-1234), suffix), f"I16_{suffix}" if suffix else "I16"
        ) == pytest.approx(-1234.0)
        assert decode_registers(
            _swap_words(encode_u32(0x12345678), suffix), f"U32_{suffix}" if suffix else "U32"
        ) == pytest.approx(float(0x12345678))
        assert decode_registers(
            _swap_words(encode_i32(-987654), suffix), f"I32_{suffix}" if suffix else "I32"
        ) == pytest.approx(-987654.0)
        assert decode_registers(
            _swap_words(encode_f32(-42.25), suffix), f"F32_{suffix}" if suffix else "F32"
        ) == pytest.approx(-42.25)
        assert decode_registers(
            _swap_words(encode_u64(0x0102030405060708), suffix),
            f"U64_{suffix}" if suffix else "U64",
        ) == pytest.approx(float(0x0102030405060708))
        assert decode_registers(
            _swap_words(encode_i64(-9876543210123), suffix), f"I64_{suffix}" if suffix else "I64"
        ) == pytest.approx(-9876543210123.0)
        assert decode_registers(
            _swap_words(encode_f64(1234.625), suffix), f"F64_{suffix}" if suffix else "F64"
        ) == pytest.approx(1234.625)

    # Full CSV closed-loop synthesis + poll covering all types & disjoint bit/byte slices
    csv_path = tmp_path / "OTH_VirtualLab_AllTypes.csv"
    lines = [
        "Modbus;Other;VirtualLab;AllTypes;;;;;;;",
        "1;1;0_0_1;BITS;;Coil_Bit;;1.000000;0.000000;;4",
        "2;2;5_0_1;BITS;;DI_Bit;;1.000000;0.000000;;4",
        "3;3;10_0_4;BITS;;Slice_Lo;;1.000000;0.000000;;4",
        "4;3;10_4_8;BITS;;Slice_Mid;;1.000000;0.000000;;4",
        "5;3;10_12_4;BITS;;Slice_Hi;;1.000000;0.000000;;4",
        "6;3;11_0;U8;;Byte_Hi;;1.000000;0.000000;;4",
        "7;3;11_1;I8;;Byte_Lo;;1.000000;0.000000;;4",
        "8;3;20_10;STRING;;Serial_Str;;1.000000;0.000000;;4",
        "9;3;30;STR7;;Model_Str7;;1.000000;0.000000;;4",
        "10;3;40_6;RAW;;Raw_Blob;;1.000000;0.000000;;4",
        "11;3;50;IP;;Device_IP;;1.000000;0.000000;;4",
        "12;3;60;IPV6;;Device_IPv6;;1.000000;0.000000;;4",
        "13;3;70;MAC;;Device_MAC;;1.000000;0.000000;;4",
        "14;4;80;U64_WB;;Counter_64_WB;;1.000000;0.000000;;4",
        "15;4;84;I64_B;;Signed_64_B;;1.000000;0.000000;;4",
        "16;4;88;F64_W;;Float_64_W;;1.000000;0.000000;;4",
    ]
    csv_path.write_bytes("\r\n".join(lines).encode("utf-8") + b"\r\n")
    report = verify_definition_loopback(csv_path, max_registers=None, skip_non_numeric=False)
    assert report["passed"] is True, report["mismatches"]
    assert report["csv_signals_verified"] == 16
    assert report["skipped_count"] == 0


@pytest.mark.parametrize(
    ("mode", "expected_exc_code"),
    [
        (FaultMode.ILLEGAL_FUNCTION, 1),
        (FaultMode.ILLEGAL_DATA_ADDRESS, 2),
        (FaultMode.ILLEGAL_DATA_VALUE, 3),
        (FaultMode.SLAVE_DEVICE_FAILURE, 4),
    ],
)
def test_fault_injection_modbus_exceptions_and_reset(
    mode: FaultMode, expected_exc_code: int
) -> None:
    """Modbus exception fault modes emit valid 0x01..0x04 exception PDUs deterministically."""
    unit = EquipmentUnit(unit_id=1, name="FaultDUT")
    unit.set_words(3, 100, encode_u16(555))
    injector = make_single_fault(mode, fc=3, address=100, trigger_on_call=2, repeat=1)

    with VirtualModbusServer({1: unit}, fault_injector=injector) as server:
        assert read_registers(server.host, server.port, 1, 3, 100, 1) == [555]
        with pytest.raises(RuntimeError, match=f"code={expected_exc_code}"):
            read_registers(server.host, server.port, 1, 3, 100, 1)
        assert read_registers(server.host, server.port, 1, 3, 100, 1) == [555]

        injector.reset()
        assert read_registers(server.host, server.port, 1, 3, 100, 1) == [555]
        with pytest.raises(RuntimeError, match=f"code={expected_exc_code}"):
            read_registers(server.host, server.port, 1, 3, 100, 1)


def test_fault_injection_all_transport_and_data_modes() -> None:
    """Verify NONE, TIMEOUT, TRUNCATED_FRAME, TID_MISMATCH, ENDIAN_SWAP, SKEW, and SENTINEL_NAN."""
    unit = EquipmentUnit(unit_id=1, name="FaultLab")
    unit.set_words(3, 100, encode_f32(123.5))
    unit.set_words(3, 102, encode_u16(777))
    unit.set_words(3, 200, [0x1111, 0x2222, 0x3333])
    unit.set_bits(1, 0, [1, 0, 1])

    # 1. NONE
    injector = make_single_fault(FaultMode.NONE, fc=3, address=100)
    with VirtualModbusServer({1: unit}, fault_injector=injector) as server:
        assert read_registers(server.host, server.port, 1, 3, 100, 2) == encode_f32(123.5)

    # 2. TIMEOUT (bounded server delay > client socket timeout)
    injector = make_single_fault(FaultMode.TIMEOUT, fc=3, address=100, delay_s=0.35)
    with VirtualModbusServer({1: unit}, fault_injector=injector) as server:
        with pytest.raises(TimeoutError):
            read_registers(server.host, server.port, 1, 3, 100, 2, timeout=0.06)
        assert read_registers(server.host, server.port, 1, 3, 100, 2, timeout=0.5) == encode_f32(
            123.5
        )

    # 3. TRUNCATED_FRAME
    injector = make_single_fault(FaultMode.TRUNCATED_FRAME, fc=3, address=100)
    with VirtualModbusServer({1: unit}, fault_injector=injector) as server:
        with pytest.raises(EOFError):
            read_registers(server.host, server.port, 1, 3, 100, 2)

    # 4. TID_MISMATCH
    injector = make_single_fault(FaultMode.TID_MISMATCH, fc=3, address=100)
    with VirtualModbusServer({1: unit}, fault_injector=injector) as server:
        with pytest.raises(RuntimeError, match="Transaction ID mismatch"):
            read_registers(server.host, server.port, 1, 3, 100, 2)

    # 5. ENDIAN_SWAP_FAULT (swaps words for multi-word, bytes for single-word, bit flip for coil)
    injector = FaultInjector(
        rules=[
            FaultRule(
                mode=FaultMode.ENDIAN_SWAP_FAULT, fc=3, address_start=100, address_end=102, repeat=2
            ),
            FaultRule(mode=FaultMode.ENDIAN_SWAP_FAULT, fc=1, address=0, repeat=1),
        ]
    )
    with VirtualModbusServer({1: unit}, fault_injector=injector) as server:
        swapped_f32 = read_registers(server.host, server.port, 1, 3, 100, 2)
        expected_f32 = encode_f32(123.5)
        assert swapped_f32 == [expected_f32[1], expected_f32[0]]
        swapped_u16 = read_registers(server.host, server.port, 1, 3, 102, 1)
        assert swapped_u16 == [((777 & 0xFF) << 8) | ((777 >> 8) & 0xFF)]
        assert read_coils(server.host, server.port, 1, 0, 1) == [0]

    # 6. OFFSET_PLUS_ONE_SKEW
    injector = make_single_fault(FaultMode.OFFSET_PLUS_ONE_SKEW, fc=3, address=200)
    with VirtualModbusServer({1: unit}, fault_injector=injector) as server:
        assert read_registers(server.host, server.port, 1, 3, 200, 2) == [0x2222, 0x3333]
        assert read_registers(server.host, server.port, 1, 3, 200, 2) == [0x1111, 0x2222]

    # 7. SENTINEL_NAN (0x7FC00000 for 32-bit float and 0xFFFF for 16-bit word)
    injector = FaultInjector(
        rules=[
            FaultRule(
                mode=FaultMode.SENTINEL_NAN, fc=3, address_start=100, address_end=102, repeat=2
            ),
        ]
    )
    with VirtualModbusServer({1: unit}, fault_injector=injector) as server:
        nan_words = read_registers(server.host, server.port, 1, 3, 100, 2)
        assert nan_words == [0x7FC0, 0x0000]
        raw_nan = struct.unpack(">f", struct.pack(">HH", *nan_words))[0]
        assert math.isnan(raw_nan)
        sentinel_word = read_registers(server.host, server.port, 1, 3, 102, 1)
        assert sentinel_word == [0xFFFF]
        assert len(injector.history) == 2


def test_odd_length_raw_and_32bit_bits_loopback(tmp_path: Path) -> None:
    """Odd-length RAW (1-byte, 5-byte) and 32-bit / cross-word BITS must round-trip cleanly."""
    csv_path = tmp_path / "OTH_VirtualLab_EdgeTypes.csv"
    csv_path.write_bytes(
        "\r\n".join(
            [
                "Modbus;Other;VirtualLab;EdgeTypes;;;;;;;",
                "1;3;10_1;RAW;;Raw1;;1.000000;0.000000;;4",
                "2;3;12_5;RAW;;Raw5;;1.000000;0.000000;;4",
                "3;3;20_0_32;BITS;;Bits32;;1.000000;0.000000;;4",
                "4;3;30_12_8;BITS;;BitsCrossWord;;1.000000;0.000000;;4",
            ]
        ).encode("utf-8")
        + b"\r\n"
    )
    report = verify_definition_loopback(csv_path, max_registers=None, skip_non_numeric=False)
    assert report["passed"] is True, report["mismatches"]
    assert report["csv_signals_verified"] == 4


def test_verify_definition_loopback_detects_missing_ini_signal(tmp_path: Path) -> None:
    """verify_definition_loopback must fail closed when a companion INI drops an expected signal."""
    csv_path = tmp_path / "MET_VirtualLab_DropSignal.csv"
    ini_path = tmp_path / "MET_VirtualLab_DropSignal.ini"
    csv_path.write_bytes(
        "\r\n".join(
            [
                "Modbus;Meter;VirtualLab;DropSignal;;;;;;;",
                "1;3;100;U16;;SignalA;;1.000000;0.000000;;4",
                "2;3;101;U16;;SignalB;;1.000000;0.000000;;4",
            ]
        ).encode("utf-8")
        + b"\r\n"
    )
    ini_path.write_bytes(
        "\r\n".join(
            [
                "Modbus_RequestsTables={",
                "1;Req1;3;0;100;2;1;2;;",
                "}",
                "Modbus_VariablesTables={",
                "1;1;SignalA;3;2;1;;;1;0;;4",
                "}",
            ]
        ).encode("utf-8")
        + b"\r\n"
    )
    report = verify_definition_loopback(csv_path, ini_path, max_registers=None)
    assert report["passed"] is False
    assert any("INI missing expected signal 'SignalB'" in msg for msg in report["mismatches"])


def test_loopback_checks_renamed_split_counter_and_rejects_mismatched_metadata(
    tmp_path: Path,
) -> None:
    csv_path = tmp_path / "Meter.csv"
    ini_path = tmp_path / "Meter.ini"
    csv_path.write_bytes(
        b"Modbus;Meter;VirtualLab;Counter;;;;;;;\r\n"
        b"1;3;100;U64;;Meter;;1;0;;4\r\n"
        b"2;3;104;U16;;Meter_HI;;1;0;;4\r\n"
    )
    ok, issues = convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path, split_64bit=True)
    assert ok, issues
    content = ini_path.read_bytes()
    assert b'"name":"Meter_1"' in content
    report = verify_definition_loopback(csv_path, ini_path, max_registers=None)
    assert report["passed"] is True, report["mismatches"]
    assert report["ini_signals_verified"] == 2

    for changed in (
        content.replace(b'"factor":"1"', b'"factor":"2"'),
        content.replace(b'"factor":"1"', b'"factor":"1.00001"'),
        content.replace(b'"offset":"0"', b'"offset":"1"'),
        content.replace(b'"unit":""', b'"unit":"Wh"'),
    ):
        ini_path.write_bytes(changed)
        report = verify_definition_loopback(csv_path, ini_path, max_registers=None)
        assert report["passed"] is False
        assert any("INI Meter: expected" in issue for issue in report["mismatches"])

    for changed in (
        content.replace(b'"index":"1"', b'"index":"2"'),
        content.replace(b'"name":"Meter_1"', b'"name":"Other"'),
        content.replace(b'"type":"U64"', b'"type":"I64"'),
        content.partition(b"\r\n")[2],
        b"# NOTE: Skipped unsupported WebdynSun type/address: Other | addr=100 | type=U64\r\n"
        + content.partition(b"\r\n")[2],
        b"".join(f"# NOTE: bad{n}\r\n".encode() for n in range(25))
        + b"# NOTE: ... and 1 more skipped rows\r\n"
        + content.partition(b"\r\n")[2],
    ):
        ini_path.write_bytes(changed)
        with pytest.raises(ValueError, match="SPLIT64"):
            verify_definition_loopback(csv_path, ini_path, max_registers=None)


def test_verify_definition_loopback_maps_sanitized_ini_signal_names(tmp_path: Path) -> None:
    """Bracketed and brace-bearing CSV names still locate their sanitized INI variables."""
    from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

    csv_path = tmp_path / "OTH_VirtualLab_SanitizedNames.csv"
    ini_path = tmp_path / "OTH_VirtualLab_SanitizedNames.ini"
    csv_path.write_bytes(
        "\r\n".join(
            [
                "Modbus;Other;VirtualLab;SanitizedNames;;;;;;;",
                "1;3;100;U16;;[Group] Signal A;;1.000000;0.000000;;4",
                "2;3;101;U16;;Preventive alarm};;1.000000;0.000000;;4",
                "3;3;102;U64;;[Group] Energy};;1.000000;0.000000;;4",
            ]
        ).encode("utf-8")
        + b"\r\n"
    )
    ok, issues = convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path, split_64bit=True)
    assert ok, issues
    report = verify_definition_loopback(csv_path, ini_path, max_registers=None)
    assert report["passed"] is True, report["mismatches"]
    assert report["csv_signals_verified"] == 3
    assert report["ini_signals_verified"] == 3


@pytest.mark.parametrize(
    "bad_kwargs",
    [
        {"fc": True},
        {"unit_id": False},
        {"address": True},
        {"address_start": False},
        {"address_end": True},
        {"trigger_on_call": True},
        {"repeat": False},
        {"delay_s": True},
    ],
)
def test_fault_rule_rejects_bool_coercion(bad_kwargs: dict[str, object]) -> None:
    """FaultRule must reject bool values on numeric parameters instead of coercing them."""
    with pytest.raises((TypeError, ValueError)):
        FaultRule(mode=FaultMode.TIMEOUT, **bad_kwargs)  # type: ignore[arg-type]


def test_virtual_lab_cli_self_test(capsys: pytest.CaptureFixture[str]) -> None:
    """CLI --self-test entrypoint must exit 0 and emit JSON PASS summary."""
    rc = main(["--self-test"])
    assert rc == 0
    captured = capsys.readouterr()
    assert '"status": "PASS"' in captured.out


def test_skip_non_numeric_skips_fc01_fc02_on_register_only_banks(tmp_path: Path) -> None:
    """skip_non_numeric=True skips FC01/FC02 on {3,4}-only banks; skip_non_numeric=False polls them."""
    csv_path = tmp_path / "OTH_VirtualLab_MixedFC.csv"
    ini_path = tmp_path / "OTH_VirtualLab_MixedFC.ini"
    csv_path.write_bytes(
        "\r\n".join(
            [
                "Modbus;Other;VirtualLab;MixedFC;;;;;;;",
                "1;1;0_0_1;BITS;;Coil0;;1.000000;0.000000;;4",
                "2;2;0_0_1;BITS;;Discrete0;;1.000000;0.000000;;4",
                "3;3;100;U16;;HoldingReg;;1.000000;0.000000;;4",
                "4;4;200_8;STRING;;ModelName;;1.000000;0.000000;;4",
            ]
        ).encode("utf-8")
        + b"\r\n"
    )
    ok_ini, issues = convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path)
    assert ok_ini, issues

    # Legacy {3, 4}-only banks (no FC01/FC02 entries) must succeed with skip_non_numeric=True.
    reg_only_unit = EquipmentUnit(
        unit_id=1,
        name="RegOnlyDUT",
        banks={3: {100: 42}, 4: {}},
    )
    with VirtualModbusServer({1: reg_only_unit}) as server:
        csv_vals = poll_sunpm_csv(
            csv_path, server.host, server.port, unit_id=1, skip_non_numeric=True
        )
        ini_vals = poll_webdynsun_ini(
            ini_path, server.host, server.port, unit_id=1, skip_non_numeric=True
        )
    assert csv_vals == {"HoldingReg": pytest.approx(42.0)}
    assert ini_vals == {"HoldingReg": pytest.approx(42.0)}

    # With full banks, skip_non_numeric=False polls FC01/FC02 and STRING cleanly.
    full_synth = build_unit_from_csv(csv_path, ini_path, unit_id=1, skip_non_numeric=False)
    with VirtualModbusServer({1: full_synth.unit}) as server:
        all_csv_vals = poll_sunpm_csv(
            csv_path, server.host, server.port, unit_id=1, skip_non_numeric=False
        )
        all_ini_vals = poll_webdynsun_ini(
            ini_path, server.host, server.port, unit_id=1, skip_non_numeric=False
        )
    assert set(all_csv_vals) == {"Coil0", "Discrete0", "HoldingReg", "ModelName"}
    assert set(all_ini_vals) == {"Coil0", "Discrete0", "HoldingReg"}

    # verify_definition_loopback stays consistent for both skip_non_numeric=True and False.
    rep_skip = verify_definition_loopback(csv_path, ini_path, skip_non_numeric=True)
    assert rep_skip["passed"] is True, rep_skip["mismatches"]
    assert rep_skip["csv_signals_verified"] == 1
    assert rep_skip["skipped_non_numeric"] == 3

    rep_full = verify_definition_loopback(csv_path, ini_path, skip_non_numeric=False)
    assert rep_full["passed"] is True, rep_full["mismatches"]
    assert rep_full["csv_signals_verified"] == 4
    assert rep_full["skipped_non_numeric"] == 0


def test_modbus_sim_facade_reexports_split_lab_modules() -> None:
    """Public virtual-lab import path stays stable after the modbus_sim.py split."""
    import DefFileGenerator.virtual_lab.modbus_sim as sim_facade
    from DefFileGenerator.core import protocol_intel
    from DefFileGenerator.virtual_lab import (
        definition_pollers,
        loopback_verify,
        register_codec,
        sim_client,
        sim_self_test,
        sim_server,
    )

    assert sim_facade.VirtualModbusServer is sim_server.VirtualModbusServer
    assert sim_facade.VALID_BYTE_ORDERS is protocol_intel.VALID_BYTE_ORDERS
    assert sim_facade.apply_byte_order is protocol_intel.apply_byte_order
    assert sim_facade.EquipmentUnit is sim_server.EquipmentUnit
    assert sim_facade.encode_u16 is register_codec.encode_u16
    assert sim_facade.decode_registers is register_codec.decode_registers
    assert sim_facade.read_registers is sim_client.read_registers
    assert sim_facade.poll_sunpm_csv is definition_pollers.poll_sunpm_csv
    assert sim_facade.verify_definition_loopback is loopback_verify.verify_definition_loopback
    assert sim_facade.run_self_test is sim_self_test.run_self_test
    assert sim_facade._word_count_for_type is register_codec._word_count_for_type
    assert sim_facade._parse_sunpm_address is register_codec._parse_sunpm_address
