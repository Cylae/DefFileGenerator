"""Independent paired gateway oracles, including corrupt and cross-wired artifacts."""

from __future__ import annotations

import json
from dataclasses import replace
from pathlib import Path

import pytest

from DefFileGenerator.core.paired_domain import Point
from DefFileGenerator.core.paired_render import render_pair, verify_pair
from DefFileGenerator.core.validator import validate_csv_text_detailed
from DefFileGenerator.webdynsun_ini import (
    read_split_metadata,
    reassemble_split_value,
    verify_webdynsun_ini,
)

DEVICE = ("Lab", "Demo", "Meter")
VOLTAGE = Point("volts", "Voltage", 3, 0, "U16", "ABCD", "0.1", "0", "V", "", 4, None, 1)
ENERGY = Point("total", "Energy", 3, 100, "U64", "ABCD", "0.01", "-40", "kWh", "E_TOT", 4, None, 4)
VECTORS = Path(__file__).resolve().parents[1] / "benchmarks" / "cases" / "wire64.json"


def test_contiguous_words_and_signed_scale_have_exact_physical_bytes(tmp_path: Path) -> None:
    points = (
        VOLTAGE,
        Point("amp", "Current", 3, 1, "I32", "CDAB", "0.00000001", "-5", "A", "", 4, None, 2),
        Point("temp", "Heat", 4, 3, "I16", "BADC", "1", "0", "°C", "", 2, None, 1),
    )
    pm, classic = render_pair(*DEVICE, points)
    assert (
        pm
        == (
            "Modbus;Meter;Lab;Demo;;;;;;;\r\n"
            "1;3;0;U16;;Voltage;;0.1;0;V;4\r\n"
            "2;3;1;I32_W;;Current;;0.00000001;-5;A;4\r\n"
            "3;4;3;I16_B;;Heat;;1;0;°C;2\r\n"
        ).encode()
    )
    assert (
        classic
        == (
            "Modbus_RequestsTables={\r\n"
            "1;Req1;3;0;0;3;1;2;;\r\n"
            "2;Req2;4;0;3;1;1;2;;\r\n"
            "}\r\n\r\nModbus_VariablesTables={\r\n"
            "1;1;Voltage;3;2;1;;;0.1;0;V;4\r\n"
            "2;1;Current;6;1;2;;;0.00000001;-5;A;4\r\n"
            "3;2;Heat;4;1;1;;;1;0;°C;2\r\n"
            "}\r\n"
        ).encode()
    )
    verify_pair(*DEVICE, points, pm, classic)
    assert render_pair(*DEVICE, points) == (pm, classic)
    path = tmp_path / "meter.ini"
    path.write_bytes(classic)
    assert verify_webdynsun_ini(path) == (True, [])
    assert validate_csv_text_detailed(pm.decode(), filename="meter.csv", strict=True).is_valid


@pytest.mark.parametrize(
    ("order", "first", "second", "suffix"),
    [
        ("ABCD", "HI", "LO", ""),
        ("CDAB", "LO", "HI", "_W"),
        ("BADC", "HI", "LO", "_B"),
        ("DCBA", "LO", "HI", "_WB"),
    ],
)
@pytest.mark.parametrize(("kind", "value"), [("U64", "unsigned"), ("I64", "signed")])
def test_raw_halves_survive_wire_permutations(
    order: str, first: str, second: str, suffix: str, kind: str, value: str
) -> None:
    points = (replace(ENERGY, kind=kind, order=order, address=65532),)
    pm, classic = render_pair(*DEVICE, points)
    verify_pair(*DEVICE, points, pm, classic)
    assert pm.decode().splitlines()[1:] == [
        f"1;3;65532;U32;;Energy_{first};;1;0;;4",
        f"2;3;65534;U32;;Energy_{second};;1;0;;4",
    ]
    text = classic.decode()
    assert "1;Req1;3;0;65532;4;1;2;;\r\n" in text
    assert f"1;1;Energy_{first};5;2;1;;;1;0;;4\r\n" in text
    assert f"2;1;Energy_{second};5;2;3;;;1;0;;4\r\n" in text
    (metadata,) = read_split_metadata(text)
    assert metadata["type"] == kind + suffix
    assert metadata["factor"] == "0.01" and metadata["offset"] == "-40"
    assert metadata["unit"] == "kWh"
    vectors = json.loads(VECTORS.read_text(encoding="utf-8"))
    assert len(vectors) == 7
    for vector in vectors:
        wire = vector[order]
        halves = {
            "Energy_" + first: int(wire[:8], 16),
            "Energy_" + second: int(wire[8:], 16),
        }
        assert reassemble_split_value(metadata, halves) == int(vector[value])


def test_splits_are_dedicated_even_when_disabled_and_surrounded_by_scalars() -> None:
    points = (
        replace(VOLTAGE, address=99),
        ENERGY,
        replace(ENERGY, id="f64", name="Double", address=104, kind="F64", action=0, tag=""),
        replace(VOLTAGE, id="tail", name="Last", address=108),
    )
    pm, classic = render_pair(*DEVICE, points)
    verify_pair(*DEVICE, points, pm, classic)
    assert pm.splitlines()[4:6] == [
        b"4;3;104;U32;;Double_HI;;1;0;;0",
        b"5;3;106;U32;;Double_LO;;1;0;;0",
    ]
    first, second = read_split_metadata(classic.decode())
    assert first["request"] == first["index"] == "2"
    assert second["request"] == second["index"] == "3"
    assert reassemble_split_value(second, {"Double_HI": 0xBFF00000, "Double_LO": 0}) == -1.0
    assert b"4;Req4;3;0;108;1;1;2;;\r\n" in classic


def test_single_bits_and_write_widths_use_dedicated_requests() -> None:
    points = (
        Point("on", "On", 1, 0, "BITS", "ABCD", "1", "0", "", "CMD_ON", 1, 5, 1),
        Point("run", "Run", 2, 0, "BITS", "ABCD", "1", "0", "", "STATE", 8, None, 1),
        VOLTAGE,
        replace(VOLTAGE, id="set", name="Set", address=1, action=1, write_fc=6),
        Point("out", "Out", 3, 2, "F32", "CDAB", "1", "0", "V", "", 1, 16, 2),
    )
    pm, classic = render_pair(*DEVICE, points)
    verify_pair(*DEVICE, points, pm, classic)
    assert pm.splitlines()[1:3] == [
        b"1;1;0_0_1;BITS;;On;CMD_ON;1;0;;1",
        b"2;2;0_0_1;BITS;;Run;STATE;1;0;;8",
    ]
    assert classic.splitlines()[1:6] == [
        b"1;Req1;1;5;0;1;1;1;;",
        b"2;Req2;2;0;0;1;1;2;;",
        b"3;Req3;3;0;0;1;1;2;;",
        b"4;Req4;3;6;1;1;1;1;;",
        b"5;Req5;3;16;2;2;1;1;;",
    ]
    assert b"5;5;Out;8;1;1;;;1;0;V;1\r\n" in classic


def test_reads_pack_to_32_and_stop_at_gaps() -> None:
    points = tuple(
        replace(VOLTAGE, id=f"p{a}", name=f"Pin {a}", address=a) for a in [*range(33), 34]
    )
    pm, classic = render_pair(*DEVICE, points)
    verify_pair(*DEVICE, points, pm, classic)
    assert classic.splitlines()[1:4] == [
        b"1;Req1;3;0;0;32;1;2;;",
        b"2;Req2;3;0;32;1;1;2;;",
        b"3;Req3;3;0;34;1;1;2;;",
    ]


def test_original_spelling_and_exact_decimals_survive_both_targets() -> None:
    points = (replace(VOLTAGE, name="État   ③", unit="%", factor="-0.000000000000000000000001"),)
    pm, classic = render_pair(*DEVICE, points)
    verify_pair(*DEVICE, points, pm, classic)
    for data in (pm, classic):
        assert ";État   ③;".encode() in data
        assert b";-0.000000000000000000000001;0;%;4\r\n" in data


@pytest.mark.parametrize("order", ["ABCD", "BADC", "CDAB", "DCBA"])
def test_coordinated_swaps_and_signedness_changes_cannot_hide_behind_parity(order: str) -> None:
    points = (replace(ENERGY, order=order),)
    pm, classic = render_pair(*DEVICE, points)

    def exchange(data: bytes) -> bytes:
        # Leave the parent metadata alone and exchange only physical channel names.
        return (
            data.replace(b";Energy_HI;", b";tmp;")
            .replace(b";Energy_LO;", b";Energy_HI;")
            .replace(b";tmp;", b";Energy_LO;")
        )

    with pytest.raises(ValueError):
        verify_pair(*DEVICE, points, exchange(pm), exchange(classic))
    with pytest.raises(ValueError):
        verify_pair(
            *DEVICE, points, pm.replace(b";U32;", b";I32;"), classic.replace(b";5;2;", b";5;1;")
        )
    with pytest.raises(ValueError):
        verify_pair(*DEVICE, points, pm, classic.replace(b'"type":"U64', b'"type":"I64'))


@pytest.mark.parametrize(
    ("before", "after"),
    [
        (b"Modbus;", b"\xef\xbb\xbfModbus;"),
        (b"Lab", b"Other"),
        (b"Voltage", b'"Voltage"'),
        (b"1;3;0;U16", b"1;3;1;U16"),
        (b"1;3;0;U16", b"2;3;0;U16"),
        (b"U16", b"I16"),
        (b"U16", b"U16_B"),
        (b"0.1;0;V", b"0.1;1;V"),
        (b"100;U32", b"100;U64"),
        (b"Energy_HI", b"Energy_LO"),
        (b"102;U32", b"103;U32"),
        (b"\r\n", b"\n"),
        (b"Energy_LO", b"\xff"),
        (b"Energy_HI", b"=formula"),
        (b"Energy_HI", b"Energy_HI;"),
    ],
)
def test_pm_mutations_block_approval(before: bytes, after: bytes) -> None:
    points = (VOLTAGE, ENERGY)
    pm, classic = render_pair(*DEVICE, points)
    assert before in pm
    with pytest.raises(ValueError):
        verify_pair(*DEVICE, points, pm.replace(before, after, 1), classic)


@pytest.mark.parametrize(
    ("before", "after"),
    [
        (b'"factor":"0.01"', b'"factor":"1"'),
        (b'"type":"U64"', b'"type":"U64_W"'),
        (b'"address":100', b'"address":100,"address":100'),
        (b'"address":100', b'"address":100.0'),
        (b'"index":"2"', b'"index":"3"'),
        (b'"type":"U64"', b'"type":{}'),
        (b'"type":"U64"', b'"type":'),
        (b"2;Req2;3;0;100;4", b"2;Req2;3;0;100;5"),
        (b"2;Req2;3;0;100;4", b"2;Req2;3;0;101;4"),
        (b"2;Req2;3;0;100;4;1;2", b"2;Req2;3;16;100;4;1;1"),
        (b"2;2;Energy_HI", b"2;1;Energy_HI"),
        (b"Energy_LO;5;2;3", b"Energy_LO;5;2;1"),
        (b"Voltage;3;2", b"Voltage;3;1"),
        (b"Voltage;3;2", b"Voltage;4;2"),
        (b"Voltage;3;2", b"Voltage;9;2"),
        (b"1;;;0.1;0;V;4", b"1;;;0.1;0;V;1"),
        (b"Modbus_VariablesTables={", b"Modbus_VariablesTables={\r\n[section]"),
        (b"Modbus_RequestsTables={", b"Modbus_RequestsTables={\r\n}"),
        (b"}\r\n", b""),
        (b"# SPLIT64 ", b"# SKIP "),
        (b"\r\n", b"\r\r\n"),
        (b"1;1;Voltage", b"1;1;Voltage\x00"),
    ],
)
def test_classic_mutations_block_approval(before: bytes, after: bytes) -> None:
    points = (VOLTAGE, ENERGY)
    pm, classic = render_pair(*DEVICE, points)
    assert before in classic
    with pytest.raises(ValueError):
        verify_pair(*DEVICE, points, pm, classic.replace(before, after, 1))


@pytest.mark.parametrize(
    "points",
    [
        (),
        (replace(ENERGY, address=65533),),
        (replace(ENERGY, action=1, write_fc=16),),
        (replace(VOLTAGE, order="CDAB"),),
        (replace(VOLTAGE, factor="0"),),
        (replace(VOLTAGE, factor="-0.0"),),
        (replace(VOLTAGE, factor="1e3"),),
        (replace(VOLTAGE, tag="CMD_ON"),),
        (replace(VOLTAGE, tag="bad-tag"),),
        (replace(VOLTAGE, tag="CUSTOM"), replace(ENERGY, tag="CUSTOM")),
        (replace(VOLTAGE, fc=4), ENERGY),
        (replace(VOLTAGE, action=1, write_fc=16),),
        (replace(VOLTAGE, action=4, write_fc=6),),
        (replace(VOLTAGE, kind="BITS", fc=1),),
        (replace(VOLTAGE, kind="U16_B"),),
        (replace(VOLTAGE, name="a", id="total"), ENERGY),
        (replace(VOLTAGE, kind="U32", count=2, order="DCBA"),),
        (replace(VOLTAGE, name="Energy_HI"), ENERGY),
        (replace(VOLTAGE, name="=1+2"),),
        (replace(VOLTAGE, name="a;b"),),
        (replace(VOLTAGE, name="a\n[section]"),),
    ],
)
def test_unsafe_plans_never_become_physical_rows(points: tuple[Point, ...]) -> None:
    with pytest.raises(ValueError):
        render_pair(*DEVICE, points)
