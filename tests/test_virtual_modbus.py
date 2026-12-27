"""Poll a real loopback Modbus TCP slave using generated CSV and Classic INI files."""

from __future__ import annotations

import csv
import multiprocessing
import socket
import struct
import time
from collections.abc import Iterator
from pathlib import Path

import pytest

from DefFileGenerator.def_gen import Generator, GeneratorConfig, run_generator
from DefFileGenerator.webdynsun_ini import (
    convert_sunpm_csv_to_webdynsun_ini,
    verify_webdynsun_ini,
)


def _read(sock: socket.socket, size: int) -> bytes:
    data = bytearray()
    for _ in range(size):
        part = sock.recv(size - len(data))
        if not part:
            raise ConnectionError("Short Modbus TCP frame")
        data.extend(part)
        if len(data) == size:
            break
    return bytes(data)


def _serve(listener: socket.socket, stop) -> None:
    # Independent wire images, including negative values and a non-symmetric counter.
    # Keyed by unit, read function and PDU address. No access to the generated files.
    banks = {
        (1, 1): {0: 1},
        (1, 2): {0: 0},
        (1, 3): {0: 2305, 1: 0xFFE7, 2: 0x4248, 3: 0, 10: 0, 11: 0, 12: 0},
        (1, 4): {0: 0xFFFF, 1: 0x0002},
        (2, 4): {100: 0xABCD, 101: 0x1234, 102: 0x3412, 103: 0xCDAB, 104: 0xCDAB, 105: 0x3412},
        (3, 3): {65532: 0x1234, 65533: 0x5678, 65534: 0x9ABC, 65535: 0xDEF0},
    }
    listener.settimeout(0.1)
    deadline = time.monotonic() + 60
    with listener:
        while not stop.is_set() and time.monotonic() < deadline:
            try:
                conn, _ = listener.accept()
            except TimeoutError:
                continue
            with conn:
                conn.settimeout(2)
                tx, protocol, length, unit = struct.unpack(">HHHB", _read(conn, 7))
                assert protocol == 0 and 6 <= length <= 254
                pdu = _read(conn, length - 1)
                fc, address, count = struct.unpack(">BHH", pdu[:5])
                if fc in (6, 16):
                    assert unit == 1
                    if fc == 6:
                        assert address == 10 and len(pdu) == 5
                        banks[1, 3][10] = count
                    else:
                        assert address == 11 and count == 2 and pdu[5] == 4
                        banks[1, 3][11], banks[1, 3][12] = struct.unpack(">HH", pdu[6:])
                    reply = pdu[:5]
                else:
                    assert len(pdu) == 5 and 1 <= count <= 125
                    bank = banks[unit, fc]
                    words = [bank[address + i] for i in range(count)]
                    if fc <= 2:
                        packed = sum(bit << i for i, bit in enumerate(words))
                        data = packed.to_bytes((count + 7) // 8, "little")
                    else:
                        data = struct.pack(f">{count}H", *words)
                    reply = bytes((fc, len(data))) + data
                conn.sendall(struct.pack(">HHHB", tx, 0, len(reply) + 1, unit) + reply)


@pytest.fixture(scope="module")
def slave() -> Iterator[int]:
    ctx = multiprocessing.get_context("spawn")
    stop = ctx.Event()
    with socket.socket() as listener:
        listener.bind(("127.0.0.1", 0))
        listener.listen()
        port = listener.getsockname()[1]
        child = ctx.Process(target=_serve, args=(listener, stop))
        child.start()
    try:
        yield port
    finally:
        stop.set()
        child.join(timeout=5)
        if child.is_alive():
            child.kill()
            child.join(timeout=5)
        status = child.exitcode
        child.close()
        assert status == 0


def _query(port: int, unit: int, fc: int, address: int, count: int, payload: bytes = b"") -> bytes:
    request = struct.pack(">BHH", fc, address, count) + payload
    with socket.create_connection(("127.0.0.1", port), timeout=5) as conn:
        conn.sendall(struct.pack(">HHHB", 42, 0, len(request) + 1, unit) + request)
        tx, protocol, length, target = struct.unpack(">HHHB", _read(conn, 7))
        assert (tx, protocol, target) == (42, 0, unit)
        assert 3 <= length <= 254
        pdu = _read(conn, length - 1)
    if fc in (6, 16):
        assert pdu == request[:5]
        return b""
    assert pdu[:2] == bytes((fc, (count + 7) // 8 if fc <= 2 else count * 2))
    assert len(pdu) == pdu[1] + 2
    return pdu[2:]


def _poll_csv(path: Path, port: int, unit: int) -> dict[str, float]:
    formats = {"U16": "H", "I16": "h", "U32": "I", "I32": "i", "F32": "f", "U64": "Q"}
    values = {}
    with path.open(encoding="utf-8", newline="") as stream:
        reader = csv.reader(stream, delimiter=";", strict=True)
        assert len(next(reader)) == 11
        for _, fc, addr, dtype, _, name, _, a, b, _, _ in reader:
            base, _, swap = dtype.partition("_")
            if base == "BITS":
                start, bit, length = map(int, addr.split("_"))
                assert (bit, length) == (0, 1)
                raw = _query(port, unit, int(fc), start, 1)[0] & 1
            else:
                fmt = ">" + formats[base]
                data = _query(port, unit, int(fc), int(addr), struct.calcsize(fmt) // 2)
                words = [data[i : i + 2] for i in range(0, len(data), 2)]
                if "W" in swap:
                    words.reverse()
                if "B" in swap:
                    words = [word[::-1] for word in words]
                raw = struct.unpack(fmt, b"".join(words))[0]
            assert name not in values
            values[name] = raw if (float(a), float(b)) == (1, 0) else raw * float(a) + float(b)
    return values


def _poll_ini(path: Path, port: int, unit: int) -> dict[str, float]:
    valid, issues = verify_webdynsun_ini(path)
    assert valid, issues
    blocks = {}
    values = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        if not line or not line[0].isdigit():
            continue
        fields = line.split(";")
        if len(fields) == 10:
            idx, _, fc, write_fc, start, count, read, write, _, _ = fields
            assert read == "1"
            if write == "1":
                assert (int(write_fc), int(count)) in {(6, 1), (16, 2)}
                if write_fc == "6":
                    _query(port, unit, 6, int(start), 256)
                else:
                    _query(port, unit, 16, int(start), 2, b"\x04\x12\x34\xab\xcd")
            blocks[idx] = _query(port, unit, int(fc), int(start), int(count))
        else:
            _, idx, name, dtype, sign, pos, _, _, a, b, _, _ = fields
            offset = int(pos) - 1
            if dtype == "1":
                raw = (blocks[idx][offset // 8] >> (offset % 8)) & 1
            else:
                fmt = {"3": "h", "5": "i", "7": "f"}[dtype]
                raw = struct.unpack_from(
                    ">" + (fmt.upper() if sign == "2" else fmt), blocks[idx], 2 * offset
                )[0]
            assert name not in values
            values[name] = raw * float(a) + float(b)
    return values


@pytest.mark.parametrize("base", [0, 1])
def test_inverter_closed_loop_and_golden(tmp_path: Path, slave: int, base: int) -> None:
    csv_path = tmp_path / "INV_Lab_Test.csv"
    ini_path = csv_path.with_suffix(".ini")
    config = GeneratorConfig(
        output=str(csv_path),
        manufacturer="Lab",
        model="Test",
        address_offset=-base,
        strict_validation=True,
    )
    rows = [
        {
            "Name": "On",
            "Address": f"{base}_0_1",
            "Type": "BITS",
            "RegisterType": "FC01",
            "Action": "R",
        },
        {"Name": "Ready", "Address": f"{base}_0_1", "Type": "BITS", "RegisterType": "FC02"},
        {
            "Name": "Voltage",
            "Address": base,
            "Type": "uint16",
            "RegisterType": "FC03",
            "ScaleFactor": -1,
            "Action": "R",
        },
        {
            "Name": "Current",
            "Address": base + 1,
            "Type": "S16",
            "Factor": "1/2",
            "Offset": -1,
            "Action": "R",
        },
        {"Name": "Frequency", "Address": base + 2, "Type": "IEEE754", "Action": "R"},
        {"Name": "Power", "Address": base, "Type": "S32", "RegisterType": "FC04"},
        {
            "Name": "Limit",
            "Address": base + 10,
            "Type": "U16",
            "RegisterType": "FC06",
            "Action": "RW",
        },
        {
            "Name": "Target",
            "Address": base + 11,
            "Type": "U32",
            "RegisterType": "FC16",
            "Action": "RW",
        },
    ]
    golden = (
        b"Modbus;Inverter;Lab;Test;;;;;;;\r\n"
        b"1;1;0_0_1;BITS;;On;on;1.000000;0.000000;;4\r\n"
        b"2;2;0_0_1;BITS;;Ready;ready;1.000000;0.000000;;4\r\n"
        b"3;3;0;U16;;Voltage;voltage;0.100000;0.000000;;4\r\n"
        b"4;3;1;I16;;Current;current;0.500000;-1.000000;;4\r\n"
        b"5;3;2;F32;;Frequency;frequency;1.000000;0.000000;;4\r\n"
        b"6;4;0;I32;;Power;power;1.000000;0.000000;;4\r\n"
        b"7;3;10;U16;;Limit;limit;1.000000;0.000000;;1\r\n"
        b"8;3;11;U32;;Target;target;1.000000;0.000000;;1\r\n"
    )
    snapshots = []
    for _ in range(2):
        assert run_generator(config, rows)
        assert csv_path.read_bytes() == golden
        assert convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path) == (True, [])
        snapshots.append(ini_path.read_bytes())
    assert snapshots[0] == snapshots[1]
    assert b"\n" not in snapshots[0].replace(b"\r\n", b"")
    expected = {
        "On": 1,
        "Ready": 0,
        "Voltage": 230.5,
        "Current": -13.5,
        "Frequency": 50,
        "Power": -65534,
        "Limit": 256,
        "Target": 0x1234ABCD,
    }
    assert _poll_ini(ini_path, slave, 1) == expected
    assert _poll_csv(csv_path, slave, 1) == expected


def test_meter_endianness(tmp_path: Path, slave: int) -> None:
    path = tmp_path / "MET_Lab_Test.csv"
    rows = [
        {"Name": swap, "Address": 100 + i * 2, "Type": f"U32_{swap}", "RegisterType": "FC04"}
        for i, swap in enumerate(("W", "B", "WB"))
    ]
    assert run_generator(
        GeneratorConfig(output=str(path), category="Meter", strict_validation=True), rows
    )
    assert _poll_csv(path, slave, 2) == {"W": 0x1234ABCD, "B": 0x1234ABCD, "WB": 0x1234ABCD}


def test_battery_counter_span_and_collision(tmp_path: Path, slave: int) -> None:
    path = tmp_path / "BAT_Lab_Test.csv"
    counter = {"Name": "Lifetime", "Address": 65532, "Type": "U64", "Action": "R"}
    config = GeneratorConfig(output=str(path), category="Battery", strict_validation=True)
    assert run_generator(config, [counter])
    assert _poll_csv(path, slave, 3) == {"Lifetime": 0x123456789ABCDEF0}
    golden = path.read_bytes()
    assert not run_generator(
        config, [counter, {"Name": "Conflict", "Address": 65535, "Type": "U16"}]
    )
    assert path.read_bytes() == golden
    assert not Generator.validate_address("65533", "U64")
    ini = path.with_suffix(".ini")
    assert convert_sunpm_csv_to_webdynsun_ini(path, ini, split_64bit=True) == (True, [])
    halves = _poll_ini(ini, slave, 3)
    assert (int(halves["Lifetime_HI"]) << 32) | int(halves["Lifetime_LO"]) == 0x123456789ABCDEF0


def test_virtual_modbus_64bit_reassembly_and_u8_i8_byte_selection():
    from DefFileGenerator.virtual_lab.modbus_sim import (
        decode_registers,
        encode_f64,
        encode_i64,
        encode_u64,
    )

    # 64-bit reassembly (U64, I64, F64)
    assert decode_registers(encode_u64(0x0001020304050607), "U64") == 0x0001020304050607
    assert decode_registers(encode_i64(-123456789012345), "I64") == -123456789012345
    assert decode_registers(encode_f64(3.141592653589793), "F64") == pytest.approx(
        3.141592653589793
    )

    # U8 / I8 _0 (big-endian byte 0 / high byte) and _1 (byte 1 / low byte) selection
    # 0xFE05 -> byte 0 is 0xFE (254 unsigned / -2 signed), byte 1 is 0x05 (5 unsigned / 5 signed)
    assert decode_registers([0xFE05], "U8", bit_offset=0) == 0xFE
    assert decode_registers([0xFE05], "U8", bit_offset=1) == 0x05
    assert decode_registers([0xFE05], "I8", bit_offset=0) == -2
    assert decode_registers([0xFE05], "I8", bit_offset=1) == 5

    # BITS single-bit mask must mask higher bits (e.g. 0x0007 with bit_width=1 -> 1.0, not 3.0)
    assert decode_registers([0x0007], "BITS", bit_offset=0, bit_width=1) == 1.0
    assert decode_registers([0x0007], "BITS", bit_offset=1, bit_width=2) == 3.0
