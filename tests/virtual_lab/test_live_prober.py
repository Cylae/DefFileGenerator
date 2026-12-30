"""Unit and loopback integration tests for the read-only live commissioning prober & CLI."""

from __future__ import annotations

import io
import json
import socket
import struct
import sys
import threading
from pathlib import Path
from typing import Any

import pytest

from DefFileGenerator.cli.parser import main as cli_main
from DefFileGenerator.def_gen import GeneratorConfig, run_generator
from DefFileGenerator.error_codes import ERROR_CODE_CATALOG
from DefFileGenerator.virtual_lab.live_prober import (
    AddressProbeSpec,
    LiveProber,
    ModbusProtocolError,
    OptionalDependencyError,
    ReadOnlySafetyError,
    RtuModbusTransport,
    TargetIdentity,
    TcpModbusTransport,
    append_crc16,
    crc16_modbus,
    verify_crc16,
    verify_live_definition,
)
from DefFileGenerator.virtual_lab.modbus_sim import (
    EquipmentUnit,
    VirtualModbusServer,
    build_default_lab_units,
    build_unit_from_csv,
    encode_f32,
    encode_f64,
    encode_u32,
    poll_sunpm_csv,
)


def _reorder_for_wire(words: list[int], order: str) -> list[int]:
    """Encode big-endian words into wire words for ABCD/CDAB/BADC/DCBA."""
    out = [w & 0xFFFF for w in words]
    if order in {"BADC", "DCBA"}:
        out = [((w & 0xFF) << 8) | ((w >> 8) & 0xFF) for w in out]
    if order in {"CDAB", "DCBA"}:
        out = list(reversed(out))
    return out


class SpyModbusTransport:
    """In-memory Action Sink mock recording all transport calls across FC01..FC06."""

    def __init__(self) -> None:
        self.coils: dict[tuple[int, int], bool] = {}
        self.discretes: dict[tuple[int, int], bool] = {}
        self.holding: dict[tuple[int, int], int] = {}
        self.inputs: dict[tuple[int, int], int] = {}
        self.calls: list[tuple[str, int, int, Any]] = []
        self.closed = False

    def read_coils(self, unit_id: int, address: int, count: int) -> list[bool]:
        self.calls.append(("FC01", unit_id, address, count))
        return [self.coils.get((unit_id, address + i), False) for i in range(count)]

    def read_discrete_inputs(self, unit_id: int, address: int, count: int) -> list[bool]:
        self.calls.append(("FC02", unit_id, address, count))
        return [self.discretes.get((unit_id, address + i), False) for i in range(count)]

    def read_holding_registers(self, unit_id: int, address: int, count: int) -> list[int]:
        self.calls.append(("FC03", unit_id, address, count))
        out: list[int] = []
        for i in range(count):
            key = (unit_id, address + i)
            if key not in self.holding:
                raise ModbusProtocolError(
                    f"Illegal Data Address {address + i}",
                    fc=3,
                    address=address + i,
                    exception_code=2,
                )
            out.append(self.holding[key])
        return out

    def read_input_registers(self, unit_id: int, address: int, count: int) -> list[int]:
        self.calls.append(("FC04", unit_id, address, count))
        out: list[int] = []
        for i in range(count):
            key = (unit_id, address + i)
            if key not in self.inputs:
                raise ModbusProtocolError(
                    f"Illegal Data Address {address + i}",
                    fc=4,
                    address=address + i,
                    exception_code=2,
                )
            out.append(self.inputs[key])
        return out

    def write_register(self, unit_id: int, address: int, value: int) -> None:
        self.calls.append(("FC06", unit_id, address, value))
        self.holding[(unit_id, address)] = value & 0xFFFF

    def close(self) -> None:
        self.closed = True


def test_target_identity_validation() -> None:
    """TargetIdentity enforces valid transport, non-empty endpoint, and unit_id bounds."""
    assert TargetIdentity("tcp", "127.0.0.1:502", 0).unit_id == 0
    assert TargetIdentity("tcp", "127.0.0.1:502", 255).unit_id == 255
    assert TargetIdentity("rtu", "COM3", 1).unit_id == 1
    assert TargetIdentity("rtu", "/dev/ttyUSB0", 247).unit_id == 247

    with pytest.raises(ValueError):
        TargetIdentity("udp", "127.0.0.1:502", 1)  # type: ignore[arg-type]
    with pytest.raises(ValueError):
        TargetIdentity("tcp", "   ", 1)
    with pytest.raises(ValueError):
        TargetIdentity("tcp", "127.0.0.1:502", True)  # type: ignore[arg-type]
    with pytest.raises(ValueError):
        TargetIdentity("tcp", "127.0.0.1:502", 256)
    with pytest.raises(ValueError):
        TargetIdentity("rtu", "COM3", 0)
    with pytest.raises(ValueError):
        TargetIdentity("rtu", "COM3", 248)


def test_read_only_safety_guard_blocks_all_writes_by_default() -> None:
    """All write operations and write FCs must raise ReadOnlySafetyError when allow_writes=False."""
    assert "E_LIVE_READ_ONLY_VIOLATION" in ERROR_CODE_CATALOG
    spy = SpyModbusTransport()
    target = TargetIdentity("tcp", "127.0.0.1:502", 1)
    prober = LiveProber(target=target, transport=spy)
    assert prober.allow_writes is False

    for fn in (
        lambda: prober.write_coil(10, True),
        lambda: prober.write_coils(10, [True, False]),
        lambda: prober.write_register(10, 42),
        lambda: prober.write_registers(10, [1, 2]),
        lambda: prober.execute_fc(5, 10, True),
        lambda: prober.execute_fc(6, 10, 42),
        lambda: prober.execute_fc(15, 10, [True]),
        lambda: prober.execute_fc(16, 10, [1, 2]),
        lambda: prober.read_fc(6, 10, 1),
    ):
        with pytest.raises(ReadOnlySafetyError) as exc_info:
            fn()
        assert exc_info.value.code == "E_LIVE_READ_ONLY_VIOLATION"

    assert spy.calls == []

    # Even with allow_writes=True, target mismatch must block writes.
    writable = LiveProber(target=target, transport=spy, allow_writes=True)
    wrong_target = TargetIdentity("tcp", "127.0.0.1:502", 2)
    with pytest.raises(ReadOnlySafetyError) as mismatch_exc:
        writable.write_register(10, 99, target=wrong_target)
    assert mismatch_exc.value.code == "E_LIVE_READ_ONLY_VIOLATION"
    assert spy.calls == []

    # Matching pinned target with allow_writes=True permits write_register.
    writable.write_register(10, 99, target=target)
    assert spy.calls == [("FC06", 1, 10, 99)]


def test_target_pinning_cache_and_retarget_invalidation() -> None:
    """Reads cache per pinned target; retarget() or target mismatch immediately clears cache."""
    spy = SpyModbusTransport()
    spy.coils[(1, 5)] = True
    spy.discretes[(1, 6)] = True
    spy.holding[(1, 100)] = 123
    spy.holding[(2, 100)] = 456
    spy.inputs[(1, 200)] = 789

    t1 = TargetIdentity("tcp", "127.0.0.1:502", 1)
    t2 = TargetIdentity("tcp", "127.0.0.1:502", 2)
    prober = LiveProber(target=t1, transport=spy)

    assert prober.read_coils(5, 1) == [True]
    assert prober.read_discrete_inputs(6, 1) == [True]
    assert prober.read_holding_registers(100, 1) == [123]
    assert prober.read_input_registers(200, 1) == [789]
    assert prober.cache_size == 4
    assert len(spy.calls) == 4

    # Cached hits do not re-query transport.
    assert prober.read_holding_registers(100, 1) == [123]
    assert len(spy.calls) == 4

    # Retarget immediately clears cache and queries new unit.
    prober.retarget(t2)
    assert prober.cache_size == 0
    assert prober.read_holding_registers(100, 1) == [456]
    assert prober.cache_size == 1

    # Passing mismatched target invalidates cache immediately and raises.
    with pytest.raises(ReadOnlySafetyError):
        prober.read_holding_registers(100, 1, target=t1)
    assert prober.cache_size == 0


def test_tcp_loopback_with_virtual_modbus_server() -> None:
    """TcpModbusTransport + LiveProber must read FC03/FC04 and chunk >125 registers."""
    with VirtualModbusServer(build_default_lab_units()) as server:
        with TcpModbusTransport(server.host, server.port, timeout=2.0) as direct_tcp:
            assert direct_tcp.read_holding_registers(1, 40001, 1) == [2]
        target = TargetIdentity("tcp", f"{server.host}:{server.port}", 1)
        with LiveProber(target=target) as prober:
            status = prober.read_holding_registers(40001, 1)
            assert status == [2]

            # Retarget to BESS unit 3 and verify chunked >125 register read.
            prober.retarget(TargetIdentity("tcp", f"{server.host}:{server.port}", 3))
            cells = prober.read_input_registers(1000, 260)
            assert len(cells) == 260
            assert cells[0] == 3200

            with pytest.raises(ModbusProtocolError) as exc_info:
                prober.read_input_registers(9999, 1)
            assert exc_info.value.exception_code == 2


def test_rtu_crc16_framing_and_missing_pyserial(monkeypatch: pytest.MonkeyPatch) -> None:
    """Verify Modbus RTU CRC-16, mocked serial framing for FC01..04, and missing pyserial error."""
    assert "E_RTU_DEPENDENCY_MISSING" in ERROR_CODE_CATALOG

    # Standard Modbus RTU frame: Slave 1, FC03, addr 0, count 2 -> CRC 0x0BC4 (wire C4 0B)
    req_pdu = bytes([0x01, 0x03, 0x00, 0x00, 0x00, 0x02])
    assert crc16_modbus(req_pdu) == 0x0BC4
    framed = append_crc16(req_pdu)
    assert framed[-2:] == bytes([0xC4, 0x0B])
    assert verify_crc16(framed) is True
    assert verify_crc16(bytes([framed[0] ^ 0xFF, *framed[1:]])) is False

    # Missing pyserial raises OptionalDependencyError cleanly.
    monkeypatch.setitem(sys.modules, "serial", None)
    rtu_missing = RtuModbusTransport("COM9", baudrate=9600)
    with pytest.raises(OptionalDependencyError) as dep_exc:
        rtu_missing.read_holding_registers(1, 0, 1)
    assert dep_exc.value.code == "E_RTU_DEPENDENCY_MISSING"

    # Mocked serial object handling FC01, FC02, FC03, FC04 and exception frame.
    class FakeSerial:
        def __init__(self, **_kwargs: Any) -> None:
            self._rx = io.BytesIO()
            self.written: list[bytes] = []
            self.closed = False

        def reset_input_buffer(self) -> None:
            pass

        def flush(self) -> None:
            pass

        def write(self, data: bytes) -> int:
            self.written.append(data)
            assert verify_crc16(data)
            uid, fc, addr, count = struct.unpack(">BBHH", data[:6])
            if fc in {1, 2}:
                payload = bytes([0b00000101])
                resp = append_crc16(bytes([uid, fc, len(payload)]) + payload)
            elif fc in {3, 4} and addr == 10:
                words = struct.pack(">HH", 0x1234, 0x5678)
                resp = append_crc16(bytes([uid, fc, len(words)]) + words)
            else:
                resp = append_crc16(bytes([uid, fc | 0x80, 0x02]))
            self._rx = io.BytesIO(resp)
            return len(data)

        def read(self, size: int) -> bytes:
            return self._rx.read(size)

        def close(self) -> None:
            self.closed = True

    fake_ser = FakeSerial()
    rtu = RtuModbusTransport("COM9", baudrate=19200, serial_factory=lambda **_kw: fake_ser)
    prober = LiveProber(TargetIdentity("rtu", "COM9", 1), transport=rtu)
    assert prober.read_coils(0, 3) == [True, False, True]
    assert prober.read_discrete_inputs(0, 2) == [True, False]
    assert prober.read_holding_registers(10, 2) == [0x1234, 0x5678]
    assert prober.read_input_registers(10, 2) == [0x1234, 0x5678]
    with pytest.raises(ModbusProtocolError) as rtu_exc:
        prober.read_holding_registers(999, 1)
    assert rtu_exc.value.exception_code == 2
    rtu.close()
    assert fake_ser.closed is True


def test_fingerprint_address_convention_n_and_n_minus_1() -> None:
    """Detect N (delta=0), N-1 (delta=-1), N+1 (delta=+1), and unknown on unmapped devices."""
    with VirtualModbusServer(build_default_lab_units()) as server:
        # Unit 2 stores 0-based registers at 100..103 while 1-based doc says 101..104.
        prober = LiveProber(TargetIdentity("tcp", f"{server.host}:{server.port}", 2))
        res_minus1 = prober.fingerprint_address_convention(
            [
                AddressProbeSpec(fc=3, address=101, dtype="I16", expected_value=-2),
                AddressProbeSpec(fc=3, address=102, dtype="F32", expected_value=230.25),
                AddressProbeSpec(fc=3, address=104, dtype="U16", expected_range=(22000, 24000)),
            ]
        )
        assert res_minus1.offset_delta == -1
        assert res_minus1.detected_convention == "N-1"
        assert res_minus1.confidence >= 0.9

        # Unit 1 matches exact N (delta=0).
        prober.retarget(TargetIdentity("tcp", f"{server.host}:{server.port}", 1))
        res_zero = prober.fingerprint_address_convention(
            [
                {"fc": 3, "address": 40001, "dtype": "U16", "expected_value": 2},
                {"fc": 3, "address": 40002, "dtype": "F32", "expected_range": (10000.0, 15000.0)},
            ]
        )
        assert res_zero.offset_delta == 0
        assert res_zero.detected_convention == "N"
        assert res_zero.confidence >= 0.9

    # N+1 via mock transport and unknown on empty transport.
    spy = SpyModbusTransport()
    spy.holding[(1, 101)] = 5000
    prober_plus1 = LiveProber(TargetIdentity("tcp", "127.0.0.1:502", 1), transport=spy)
    res_plus1 = prober_plus1.fingerprint_address_convention(
        [AddressProbeSpec(fc=3, address=100, dtype="U16", expected_value=5000)]
    )
    assert res_plus1.offset_delta == 1
    assert res_plus1.detected_convention == "N+1"

    empty_prober = LiveProber(
        TargetIdentity("tcp", "127.0.0.1:502", 1), transport=SpyModbusTransport()
    )
    res_unk = empty_prober.fingerprint_address_convention([AddressProbeSpec(fc=3, address=500)])
    assert res_unk.offset_delta is None
    assert res_unk.detected_convention == "unknown"
    assert res_unk.confidence == 0.0


@pytest.mark.parametrize("order", ["ABCD", "CDAB", "BADC", "DCBA"])
def test_fingerprint_endianness_all_four_byte_orders(order: str) -> None:
    """fingerprint_endianness must identify ABCD, CDAB, BADC, and DCBA accurately."""
    spy = SpyModbusTransport()
    target_val = 50.0
    wire = _reorder_for_wire(encode_f32(target_val), order)
    spy.holding[(1, 100)] = wire[0]
    spy.holding[(1, 101)] = wire[1]

    prober = LiveProber(TargetIdentity("tcp", "127.0.0.1:502", 1), transport=spy)
    res = prober.fingerprint_endianness(3, 100, expected_min=45.0, expected_max=65.0)
    assert res.detected_byte_order == order
    assert res.confidence == pytest.approx(1.0)
    assert res.decoded_candidates[order] == pytest.approx(target_val)

    # Also test 64-bit F64 and SunSpec 0x53756E53 U32 auto-detection.
    wire64 = _reorder_for_wire(encode_f64(123456.75), order)
    for idx, w in enumerate(wire64):
        spy.holding[(1, 200 + idx)] = w
    res64 = prober.fingerprint_endianness(3, 200, expected_value=123456.75, dtype="F64")
    assert res64.detected_byte_order == order

    wire_suns = _reorder_for_wire(encode_u32(0x53756E53), order)
    spy.holding[(1, 40000)] = wire_suns[0]
    spy.holding[(1, 40001)] = wire_suns[1]
    res_suns = prober.fingerprint_endianness(3, 40000, expected_value=0x53756E53)
    assert res_suns.detected_byte_order == order


def _install_sunspec_bank(
    unit: EquipmentUnit,
    *,
    fc: int = 3,
    base_addr: int = 40000,
    models: list[tuple[int, int]] | None = None,
    terminate: bool = True,
) -> None:
    unit.set_words(fc, base_addr, encode_u32(0x53756E53))
    cursor = base_addr + 2
    for model_id, length in models or [(1, 65), (103, 50), (160, 28)]:
        unit.set_words(fc, cursor, [model_id, length])
        for offset in range(length):
            unit.set_words(fc, cursor + 2 + offset, [0])
        cursor += 2 + length
    if terminate:
        unit.set_words(fc, cursor, [0xFFFF, 0])


@pytest.mark.parametrize(("base_addr", "fc"), [(40000, 3), (40001, 3), (50000, 4)])
def test_probe_sunspec_discovery_and_max_models_bound(base_addr: int, fc: int) -> None:
    """probe_sunspec detects 0x53756E53 at 40000/40001/50000 across FC03/04 and enriches metadata."""
    unit = EquipmentUnit(unit_id=1, name="SunSpecInverter")
    _install_sunspec_bank(
        unit,
        fc=fc,
        base_addr=base_addr,
        models=[(1, 66), (103, 50), (160, 28), (64111, 4)],
        terminate=True,
    )
    with VirtualModbusServer({1: unit}) as server:
        prober = LiveProber(TargetIdentity("tcp", f"{server.host}:{server.port}", 1))
        res = prober.probe_sunspec()
        assert res.found is True
        assert res.fc == fc
        assert res.base_address == base_addr
        assert res.terminated is True
        assert res.truncated is False
        assert [m.model_id for m in res.models] == [1, 103, 160, 64111]
        assert res.models[0].category == "Common"
        assert res.models[1].category == "Inverter"
        assert res.models[1].known_model is True
        assert "W" in res.models[1].points
        assert res.models[2].point_count > 0
        assert res.models[3].known_model is False

    # Bound check: >64 max_models rejected; unterminated chain stops at max_models.
    unit_loop = EquipmentUnit(unit_id=1, name="LoopSunSpec")
    _install_sunspec_bank(
        unit_loop,
        fc=3,
        base_addr=40000,
        models=[(103, 4) for _ in range(10)],
        terminate=False,
    )
    with VirtualModbusServer({1: unit_loop}) as server:
        prober = LiveProber(TargetIdentity("tcp", f"{server.host}:{server.port}", 1))
        with pytest.raises(ValueError):
            prober.probe_sunspec(max_models=65)
        bounded = prober.probe_sunspec(max_models=5)
        assert bounded.found is True
        assert bounded.max_models_reached is True
        assert bounded.truncated is True
        assert len(bounded.models) == 5


def test_verify_live_definition_passes_and_diagnoses_skew_or_nan(tmp_path: Path) -> None:
    """verify_live_definition checks readability, finiteness, and diagnoses offset/NaN faults."""
    inv_csv = tmp_path / "INV_VirtualLab_Inverter.csv"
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
            "Address": "40099",
            "Type": "U16",
            "Name": "Disabled_Reg",
            "Tag": "",
            "Factor": "1",
            "Offset": "0",
            "Unit": "",
            "Action": "0",
        },
    ]
    assert run_generator(
        GeneratorConfig(
            output=str(inv_csv),
            manufacturer="VirtualLab",
            model="Inverter",
            category="Inverter",
            strict_validation=True,
        ),
        rows,
    )
    with VirtualModbusServer(build_default_lab_units()) as server:
        report = verify_live_definition(
            inv_csv,
            target=TargetIdentity("tcp", f"{server.host}:{server.port}", 1),
            fingerprint=True,
        )
        assert report.passed is True
        assert report.checked_count == 2
        assert report.ok_count == 2
        assert report.skipped_count == 1
        assert report.read_errors == 0
        assert report.non_finite_count == 0
        serialized = json.dumps(report.to_dict(), allow_nan=False)
        assert '"passed": true' in serialized

    # NaN float32 detection must fail passed=False and remain JSON-serializable.
    nan_csv = tmp_path / "nan_test.csv"
    nan_csv.write_text(
        "Modbus;Inverter;Lab;NaNTest;;;;;;;\r\n1;3;10;F32;;BadFloat;P_AC;1.0;0.0;W;4\r\n",
        encoding="utf-8",
    )
    spy = SpyModbusTransport()
    spy.holding[(1, 10)] = 0x7FC0
    spy.holding[(1, 11)] = 0x0000
    nan_report = verify_live_definition(
        nan_csv,
        prober=LiveProber(TargetIdentity("tcp", "127.0.0.1:502", 1), transport=spy),
    )
    assert nan_report.passed is False
    assert nan_report.non_finite_count == 1
    json.dumps(nan_report.to_dict(), allow_nan=False)

    # Skewed 1-based meter CSV against Unit 2 (0-based PDU) diagnoses N-1 skew.
    skew_csv = tmp_path / "skew_meter.csv"
    skew_csv.write_text(
        "Modbus;Meter;Lab;SkewMeter;;;;;;;\r\n"
        "1;3;101;I16;;V_SF;;1.0;0.0;;4\r\n"
        "2;3;102;F32;;Voltage;U_AC;1.0;0.0;V;4\r\n"
        "3;3;104;U16;;VoltageRaw;;0.01;0.0;V;4\r\n",
        encoding="utf-8",
    )
    with VirtualModbusServer(build_default_lab_units()) as server:
        skew_report = verify_live_definition(
            skew_csv,
            target=TargetIdentity("tcp", f"{server.host}:{server.port}", 2),
            fingerprint=True,
        )
        assert skew_report.passed is False
        assert skew_report.read_errors >= 1
        assert skew_report.address_fingerprint is not None
        assert skew_report.address_fingerprint.offset_delta == -1


def test_cli_verify_live_and_probe_json(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """CLI verify-live and probe --sunspec emit structured JSON and honest exit codes."""
    inv_csv = tmp_path / "cli_inv.csv"
    inv_csv.write_text(
        "Modbus;Inverter;Lab;CLIInv;;;;;;;\r\n"
        "1;3;40001;U16;;STATUS;STATE;1.0;0.0;;4\r\n"
        "2;3;40002;F32;;P_AC;P_AC;1.0;0.0;W;4\r\n",
        encoding="utf-8",
    )

    units = build_default_lab_units()
    sunspec_unit = EquipmentUnit(unit_id=10, name="SunSpecDUT")
    _install_sunspec_bank(sunspec_unit, fc=3, base_addr=40000, models=[(1, 65), (103, 50)])
    units[10] = sunspec_unit

    with VirtualModbusServer(units) as server:
        # 1. verify-live PASS
        cli_main(
            [
                "verify-live",
                str(inv_csv),
                "--host",
                server.host,
                "--port",
                str(server.port),
                "--unit-id",
                "1",
                "--max-registers",
                "10",
                "--fingerprint",
                "--json",
            ]
        )
        out = json.loads(capsys.readouterr().out)
        assert out["passed"] is True
        assert out["ok_count"] == 2

        # 2. verify-live FAIL on unmapped unit
        with pytest.raises(SystemExit) as fail_vl:
            cli_main(
                [
                    "verify-live",
                    str(inv_csv),
                    "--host",
                    server.host,
                    "--port",
                    str(server.port),
                    "--unit-id",
                    "99",
                    "--json",
                ]
            )
        assert fail_vl.value.code == 1
        fail_out = json.loads(capsys.readouterr().out)
        assert fail_out["passed"] is False

        # 3. probe --sunspec --fingerprint PASS
        cli_main(
            [
                "probe",
                "--sunspec",
                "--fingerprint",
                "--host",
                server.host,
                "--port",
                str(server.port),
                "--unit-id",
                "10",
                "--base",
                "40000",
                "--json",
            ]
        )
        probe_out = json.loads(capsys.readouterr().out)
        assert probe_out["read_only"] is True
        assert probe_out["sunspec"]["found"] is True
        assert [m["model_id"] for m in probe_out["sunspec"]["models"]] == [1, 103]
        assert probe_out["fingerprint"]["address_convention"]["offset_delta"] == 0
        assert probe_out["fingerprint"]["endianness"]["detected_byte_order"] == "ABCD"

        # 4. probe --sunspec FAIL when no SunSpec header exists
        with pytest.raises(SystemExit) as fail_probe:
            cli_main(
                [
                    "probe",
                    "--sunspec",
                    "--host",
                    server.host,
                    "--port",
                    str(server.port),
                    "--unit-id",
                    "1",
                    "--json",
                ]
            )
        assert fail_probe.value.code == 1
        no_suns = json.loads(capsys.readouterr().out)
        assert no_suns["sunspec"]["found"] is False

    # 5. RTU missing pyserial via CLI reports E_RTU_DEPENDENCY_MISSING cleanly.
    monkeypatch.setitem(sys.modules, "serial", None)
    with pytest.raises(SystemExit) as rtu_exit:
        cli_main(["probe", "--sunspec", "--rtu-port", "COM9", "--json"])
    assert rtu_exit.value.code == 1
    rtu_err = json.loads(capsys.readouterr().out)
    assert rtu_err["error_code"] == "E_RTU_DEPENDENCY_MISSING"

    with pytest.raises(SystemExit) as rtu_vl_exit:
        cli_main(["verify-live", str(inv_csv), "--rtu-port", "COM9", "--json"])
    assert rtu_vl_exit.value.code == 1
    rtu_vl_err = json.loads(capsys.readouterr().out)
    assert rtu_vl_err["error_code"] == "E_RTU_DEPENDENCY_MISSING"


def test_cli_text_mode_and_error_paths(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Cover non-JSON CLI reporting, missing files, fingerprint-only probe, and unsafe FC rows."""
    # Missing file in JSON and non-JSON modes
    with pytest.raises(SystemExit) as miss_json:
        cli_main(["verify-live", str(tmp_path / "missing.csv"), "--host", "127.0.0.1", "--json"])
    assert miss_json.value.code == 1
    assert json.loads(capsys.readouterr().out)["passed"] is False

    with pytest.raises(SystemExit) as miss_txt:
        cli_main(["verify-live", str(tmp_path / "missing.csv"), "--host", "127.0.0.1"])
    assert miss_txt.value.code == 1

    # Invalid unit ID in verify-live and probe
    inv_csv = tmp_path / "inv.csv"
    inv_csv.write_text(
        "Modbus;Inverter;Lab;CLIInv;;;;;;;\r\n"
        "1;3;40001;U16;;STATUS;STATE;1.0;0.0;;4\r\n"
        "2;3;40002;F32;;P_AC;P_AC;1.0;0.0;W;4\r\n",
        encoding="utf-8",
    )
    with pytest.raises(SystemExit) as bad_uid:
        cli_main(["verify-live", str(inv_csv), "--host", "127.0.0.1", "--unit-id", "999", "--json"])
    assert bad_uid.value.code == 1
    assert "unit_id" in json.loads(capsys.readouterr().out)["error"]

    with pytest.raises(SystemExit) as bad_probe_uid:
        cli_main(["probe", "--host", "127.0.0.1", "--unit-id", "999"])
    assert bad_probe_uid.value.code == 1

    units = build_default_lab_units()
    sunspec_unit = EquipmentUnit(unit_id=10, name="SunSpecDUT")
    _install_sunspec_bank(sunspec_unit, fc=3, base_addr=40000, models=[(1, 65), (103, 50)])
    units[10] = sunspec_unit

    with VirtualModbusServer(units) as server:
        # Text-mode verify-live PASS and FAIL
        cli_main(
            [
                "verify-live",
                str(inv_csv),
                "--host",
                server.host,
                "--port",
                str(server.port),
                "--unit-id",
                "1",
            ]
        )
        with pytest.raises(SystemExit) as vl_fail_txt:
            cli_main(
                [
                    "verify-live",
                    str(inv_csv),
                    "--host",
                    server.host,
                    "--port",
                    str(server.port),
                    "--unit-id",
                    "99",
                ]
            )
        assert vl_fail_txt.value.code == 1

        # Text-mode probe --sunspec --fingerprint PASS and FAIL
        cli_main(
            [
                "probe",
                "--sunspec",
                "--fingerprint",
                "--host",
                server.host,
                "--port",
                str(server.port),
                "--unit-id",
                "10",
            ]
        )
        # Fingerprint-only mode (without --sunspec)
        cli_main(
            [
                "probe",
                "--fingerprint",
                "--host",
                server.host,
                "--port",
                str(server.port),
                "--unit-id",
                "10",
                "--base",
                "40000",
                "--json",
            ]
        )
        fp_only = json.loads(capsys.readouterr().out)
        assert "sunspec" not in fp_only
        assert fp_only["fingerprint"]["address_convention"]["offset_delta"] == 0

        with pytest.raises(SystemExit) as no_suns_txt:
            cli_main(
                [
                    "probe",
                    "--sunspec",
                    "--host",
                    server.host,
                    "--port",
                    str(server.port),
                    "--unit-id",
                    "1",
                ]
            )
        assert no_suns_txt.value.code == 1

    # Mixed FC01/FC02/STRING/unsafe FC06 CSV verification via SpyModbusTransport
    mixed_csv = tmp_path / "mixed.csv"
    mixed_csv.write_text(
        "Modbus;Inverter;Lab;Mixed;;;;;;;\r\n"
        "1;1;10;U16;;Coil0;;1.0;0.0;;4\r\n"
        "2;2;20;U16;;Disc0;;1.0;0.0;;4\r\n"
        "3;3;30_8;STRING;;Serial;;1.0;0.0;;4\r\n"
        "4;6;40;U16;;UnsafeWrite;;1.0;0.0;;1\r\n",
        encoding="utf-8",
    )
    spy = SpyModbusTransport()
    spy.coils[(1, 10)] = True
    spy.discretes[(1, 20)] = False
    for i in range(4):
        spy.holding[(1, 30 + i)] = 0x4142
    mixed_report = verify_live_definition(
        mixed_csv,
        prober=LiveProber(TargetIdentity("tcp", "127.0.0.1:502", 1), transport=spy),
    )
    assert mixed_report.passed is False
    assert mixed_report.ok_count == 3
    assert mixed_report.read_errors == 1
    assert "FC=6" in (mixed_report.checks[3].error or "")
    monkeypatch.undo()


@pytest.mark.parametrize("mode", ["fin_eof", "truncate_mid_frame", "rst_immediate"])
def test_tcp_peer_disconnect_and_truncated_frame_handled_cleanly(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    mode: str,
) -> None:
    """Peer FIN/RST close or mid-frame truncation must raise ConnectionError and never crash CLI/probers."""
    stop_event = threading.Event()
    srv_sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv_sock.bind(("127.0.0.1", 0))
    srv_sock.listen(16)
    srv_sock.settimeout(0.1)
    host, port = srv_sock.getsockname()

    def serve() -> None:
        while not stop_event.is_set():
            try:
                conn, _ = srv_sock.accept()
            except TimeoutError:
                continue
            except OSError:
                break
            try:
                if mode in {"fin_eof", "truncate_mid_frame"}:
                    conn.settimeout(0.5)
                    conn.recv(12)
                if mode == "truncate_mid_frame":
                    conn.sendall(b"\x00\x01\x00\x00")
            except OSError:
                pass
            finally:
                conn.close()

    thread = threading.Thread(target=serve, daemon=True)
    thread.start()
    try:
        expected_exc: type[ConnectionError] = (
            ConnectionError if mode == "rst_immediate" else ConnectionAbortedError
        )
        with TcpModbusTransport(host, port, timeout=1.0) as tcp:
            with pytest.raises(expected_exc):
                tcp.read_holding_registers(1, 40000, 2)

        target = TargetIdentity("tcp", f"{host}:{port}", 1)
        with LiveProber(target=target, timeout=1.0) as prober:
            suns = prober.probe_sunspec(base_addresses=(40000,), fcs=(3,))
            assert suns.found is False

            fp = prober.fingerprint_address_convention([AddressProbeSpec(fc=3, address=100)])
            assert fp.detected_convention == "unknown"
            assert fp.offset_delta is None

        inv_csv = tmp_path / "disconnect_inv.csv"
        inv_csv.write_text(
            "Modbus;Inverter;Lab;DiscInv;;;;;;;\r\n1;3;40001;U16;;STATUS;STATE;1.0;0.0;;4\r\n",
            encoding="utf-8",
        )
        vl_report = verify_live_definition(inv_csv, target=target, timeout=1.0)
        assert vl_report.passed is False
        assert vl_report.read_errors == 1

        with pytest.raises(SystemExit) as probe_exit:
            cli_main(["probe", "--sunspec", "--host", host, "--port", str(port), "--json"])
        assert probe_exit.value.code == 1
        probe_payload = json.loads(capsys.readouterr().out)
        assert probe_payload["sunspec"]["found"] is False

        with pytest.raises(SystemExit) as vl_exit:
            cli_main(["verify-live", str(inv_csv), "--host", host, "--port", str(port), "--json"])
        assert vl_exit.value.code == 1
        vl_payload = json.loads(capsys.readouterr().out)
        assert vl_payload["passed"] is False
    finally:
        stop_event.set()
        srv_sock.close()
        thread.join(timeout=2.0)


def test_bool_vs_int_and_timeout_validation_regressions() -> None:
    """Reject bool stopbits/FCs and non-finite/non-positive timeouts unconditionally."""
    with pytest.raises(ValueError, match="stopbits"):
        RtuModbusTransport("COM9", stopbits=True)  # type: ignore[arg-type]

    spy = SpyModbusTransport()
    target = TargetIdentity("tcp", "127.0.0.1:502", 1)

    for bad_timeout in (0.0, -1.0, float("nan"), float("inf"), True):
        with pytest.raises(ValueError, match="timeout"):
            LiveProber(target=target, transport=spy, timeout=bad_timeout)  # type: ignore[arg-type]

    prober = LiveProber(target=target, transport=spy, timeout=1.5)
    with pytest.raises(ValueError, match="function code"):
        prober.read_fc(True, 0, 1)  # type: ignore[arg-type]
    with pytest.raises(ValueError, match="function code"):
        prober.execute_fc(True, 0, 1)  # type: ignore[arg-type]
    with pytest.raises(ValueError, match="function code"):
        prober.fingerprint_endianness(True, 0)  # type: ignore[arg-type]
    with pytest.raises(ValueError, match="function code"):
        prober.probe_sunspec(fcs=(True,))  # type: ignore[arg-type]
    with pytest.raises(ValueError, match="base_address"):
        prober.probe_sunspec(base_addresses=(True,))  # type: ignore[arg-type]
    with pytest.raises(ValueError, match="function code"):
        prober.fingerprint_address_convention([{"fc": True, "address": 100}])


def test_cross_stream_virtual_lab_fc01_fc02_and_fault_injection(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    """Cross-stream 2A+2B integration: LiveProber + verify-live against FC01/FC02 + FaultInjector."""
    from DefFileGenerator.virtual_lab import (
        FaultInjector,
        FaultMode,
        FaultRule,
        make_single_fault,
    )

    unit = EquipmentUnit(unit_id=7, name="CrossStreamDUT")
    unit.set_bits(1, 0, [1, 0, 1])
    unit.set_bits(2, 10, [0, 1])
    unit.set_words(3, 100, encode_f32(50.0))
    unit.set_words(3, 102, [1234])

    csv_path = tmp_path / "OTH_VirtualLab_CrossStream.csv"
    csv_path.write_bytes(
        "\r\n".join(
            [
                "Modbus;Other;VirtualLab;CrossStream;;;;;;;",
                "1;1;0_0_1;BITS;;Coil0;;1.000000;0.000000;;4",
                "2;2;11_0_1;BITS;;Discrete11;;1.000000;0.000000;;4",
                "3;3;100;F32;;GridFreq;;1.000000;0.000000;Hz;4",
                "4;3;102;U16;;StatusWord;;1.000000;0.000000;;4",
            ]
        ).encode("utf-8")
        + b"\r\n"
    )

    # 1. Clean baseline with FC01/FC02/FC03 via LiveProber + CLI verify-live
    with VirtualModbusServer({7: unit}) as server:
        target = TargetIdentity("tcp", f"{server.host}:{server.port}", 7)
        with LiveProber(target=target) as prober:
            assert prober.read_coils(0, 3) == [True, False, True]
            assert prober.read_discrete_inputs(10, 2) == [False, True]

        cli_main(
            [
                "verify-live",
                str(csv_path),
                "--host",
                server.host,
                "--port",
                str(server.port),
                "--unit-id",
                "7",
                "--json",
            ]
        )
        baseline = json.loads(capsys.readouterr().out)
        assert baseline["passed"] is True
        assert baseline["ok_count"] == 4
        assert baseline["read_errors"] == 0

    # 2. FaultMode.ILLEGAL_DATA_ADDRESS on FC02 Discrete Input causes verify-live failure
    ida_injector = make_single_fault(
        FaultMode.ILLEGAL_DATA_ADDRESS,
        fc=2,
        address=11,
        unit_id=7,
        repeat=1,
    )
    with VirtualModbusServer({7: unit}, fault_injector=ida_injector) as server:
        with pytest.raises(SystemExit) as ida_exit:
            cli_main(
                [
                    "verify-live",
                    str(csv_path),
                    "--host",
                    server.host,
                    "--port",
                    str(server.port),
                    "--unit-id",
                    "7",
                    "--json",
                ]
            )
        assert ida_exit.value.code == 1
        ida_out = json.loads(capsys.readouterr().out)
        assert ida_out["passed"] is False
        assert ida_out["read_errors"] == 1
        assert ida_out["checks"][1]["status"] == "read_error"
        assert len(ida_injector.history) == 1
        assert ida_injector.history[0]["mode"] == "illegal_data_address"

    # 3. FaultMode.OFFSET_PLUS_ONE_SKEW across FC03 triggers verify-live failure + N-1 diagnosis
    skew_unit = EquipmentUnit(unit_id=7, name="SkewDUT")
    skew_unit.set_bits(1, 0, [1, 0, 1])
    skew_unit.set_bits(2, 10, [0, 1])
    skew_unit.set_words(3, 102, [1234])  # mapped at 102, while CSV asks for 102 and skew reads 103
    skew_injector = FaultInjector(
        rules=[
            FaultRule(
                mode=FaultMode.OFFSET_PLUS_ONE_SKEW,
                fc=3,
                address_start=100,
                address_end=105,
                unit_id=7,
                repeat=None,
            )
        ]
    )
    skew_csv = tmp_path / "OTH_VirtualLab_SkewOnly.csv"
    skew_csv.write_bytes(
        "\r\n".join(
            [
                "Modbus;Other;VirtualLab;SkewOnly;;;;;;;",
                "1;3;102;U16;;StatusWord;;1.000000;0.000000;;4",
            ]
        ).encode("utf-8")
        + b"\r\n"
    )
    with VirtualModbusServer({7: skew_unit}, fault_injector=skew_injector) as server:
        with pytest.raises(SystemExit) as skew_exit:
            cli_main(
                [
                    "verify-live",
                    str(skew_csv),
                    "--host",
                    server.host,
                    "--port",
                    str(server.port),
                    "--unit-id",
                    "7",
                    "--fingerprint",
                    "--json",
                ]
            )
        assert skew_exit.value.code == 1
        skew_out = json.loads(capsys.readouterr().out)
        assert skew_out["passed"] is False
        assert skew_out["read_errors"] == 1
        assert skew_out["address_fingerprint"]["offset_delta"] == -1
        assert skew_out["address_fingerprint"]["detected_convention"] == "N-1"

    # 4. FaultMode.ENDIAN_SWAP_FAULT causes LiveProber + verify-live --fingerprint to detect CDAB
    endian_injector = FaultInjector(
        rules=[
            FaultRule(
                mode=FaultMode.ENDIAN_SWAP_FAULT,
                fc=3,
                address_start=100,
                address_end=101,
                unit_id=7,
                repeat=None,
            )
        ]
    )
    with VirtualModbusServer({7: unit}, fault_injector=endian_injector) as server:
        target = TargetIdentity("tcp", f"{server.host}:{server.port}", 7)
        with LiveProber(target=target) as prober:
            fp = prober.fingerprint_endianness(3, 100, expected_value=50.0, dtype="F32")
            assert fp.detected_byte_order == "CDAB"

        cli_main(
            [
                "verify-live",
                str(csv_path),
                "--host",
                server.host,
                "--port",
                str(server.port),
                "--unit-id",
                "7",
                "--fingerprint",
                "--json",
            ]
        )
        endian_out = json.loads(capsys.readouterr().out)
        assert endian_out["endianness_fingerprint"]["detected_byte_order"] == "CDAB"


def test_verify_live_definition_cross_word_bits_matches_poll_sunpm_csv(tmp_path: Path) -> None:
    """verify_live_definition must read 2 words for cross-word/32-bit BITS slices."""
    csv_path = tmp_path / "OTH_VirtualLab_CrossWordBits.csv"
    csv_path.write_bytes(
        "\r\n".join(
            [
                "Modbus;Other;VirtualLab;CrossWordBits;;;;;;;",
                "1;3;10_16_1;BITS;;BitHighWord;;1.000000;0.000000;;4",
                "2;3;30_12_8;BITS;;BitsCrossWord;;2.000000;1.000000;;4",
                "3;3;20_0_32;BITS;;BitsFull32;;1.000000;0.000000;;4",
            ]
        ).encode("utf-8")
        + b"\r\n"
    )
    synth = build_unit_from_csv(csv_path, unit_id=1, max_registers=None, skip_non_numeric=False)
    with VirtualModbusServer({1: synth.unit}) as server:
        polled = poll_sunpm_csv(
            csv_path, server.host, server.port, unit_id=1, skip_non_numeric=False
        )
        report = verify_live_definition(
            csv_path,
            target=TargetIdentity("tcp", f"{server.host}:{server.port}", 1),
        )

    assert report.passed is True
    assert report.checked_count == 3
    assert report.ok_count == 3
    assert report.read_errors == 0
    for check in report.checks:
        assert check.status == "ok"
        assert len(check.raw_words) == 2
        assert check.value is not None and check.value > 0.0
        assert check.scaled_value is not None and check.scaled_value > 0.0
        assert check.scaled_value == pytest.approx(float(polled[check.name]))
        assert check.scaled_value == pytest.approx(float(synth.expected_values[check.name]))


def test_live_prober_facade_reexports_split_modules() -> None:
    """Public live-prober import path stays stable after the live_prober.py split."""
    import DefFileGenerator.virtual_lab.live_prober as live_facade
    from DefFileGenerator.sunspec import models_registry
    from DefFileGenerator.virtual_lab import (
        live_engine,
        live_errors,
        live_results,
        live_verify,
        modbus_crc,
        modbus_transport,
    )

    assert live_facade.LiveProber is live_engine.LiveProber
    assert live_facade.get_sunspec_model is models_registry.get_sunspec_model
    assert live_facade.ReadOnlySafetyError is live_errors.ReadOnlySafetyError
    assert live_facade.TargetIdentity is modbus_transport.TargetIdentity
    assert live_facade.TcpModbusTransport is modbus_transport.TcpModbusTransport
    assert live_facade.crc16_modbus is modbus_crc.crc16_modbus
    assert live_facade.verify_live_definition is live_verify.verify_live_definition
    assert live_facade.LiveVerifyReport is live_results.LiveVerifyReport
