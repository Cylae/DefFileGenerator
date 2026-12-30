"""Independent paired-profile admission and arithmetic oracles."""

from __future__ import annotations

import json
import random
from pathlib import Path
from typing import Any

import pytest

from DefFileGenerator.core.paired_domain import (
    decode_counter,
    normalize_address,
    plan_points,
)


def sample(**changes: Any) -> dict[str, Any]:
    row = dict(
        id="power",
        name="Power",
        fc=3,
        address="100",
        basis="pdu",
        kind="I16",
        order="ABCD",
        gain="1",
        divisor="1",
        offset="0",
        unit="W",
        tag="",
        action=4,
        write_fc=None,
        count=1,
        sentinels=[],
        provenance={},
    )
    row.update(changes)
    return row


@pytest.mark.parametrize(
    ("literal", "basis", "fc", "expected"),
    [
        ("40001", "pdu", 3, 40001),
        ("40001", "one", 3, 40000),
        ("40001", "modicon5", 3, 0),
        ("00001", "modicon5", 1, 0),
        ("10001", "modicon5", 2, 0),
        ("30001", "modicon5", 4, 0),
        ("465536", "modicon6", 3, 65535),
        ("5000", "hex", 3, 20480),
        ("FFFF", "hex", 4, 65535),
        ("65536", "one", 4, 65535),
        ("012", "pdu", 4, 12),
    ],
)
def test_address_oracles(literal: str, basis: str, fc: int, expected: int) -> None:
    assert normalize_address(literal, basis, fc) == expected


def test_address_property_all_legal_pdu_words() -> None:
    for address in range(65536):
        assert normalize_address(str(address), "pdu", 3) == address
        assert normalize_address(str(address + 1), "one", 4) == address
        assert normalize_address(f"4{address + 1:05d}", "modicon6", 3) == address


@pytest.mark.parametrize(
    "changes",
    [
        {"fc": True},
        {"fc": 6},
        {"address": True},
        {"address": "0", "basis": "one"},
        {"address": "40001", "basis": "modicon5", "fc": 4},
        {"basis": "unspecified"},
        {"address": "40000", "basis": "modicon5"},
        {"address": "400001", "basis": "modicon5"},
        {"address": "65536"},
        {"address": "0xFFFF"},
        {"address": "−1"},
        {"address": "1_0"},
        {"address": "9" * 100000},
        {"address": "65533", "kind": "U64", "count": 4},
        {"count": True},
        {"count": 2},
        {"kind": "UNKNOWN"},
        {"order": "DCBA"},
        {"order": "BADC", "kind": "F32", "count": 2},
        {"gain": True},
        {"gain": "0"},
        {"divisor": "0"},
        {"divisor": "3"},
        {"gain": "1e-10000"},
        {"offset": "NaN"},
        {"offset": "Infinity"},
        {"unit": "mW", "tag": "E_TOT"},
        {"name": "\u200b=TEST"},
        {"name": "＋TEST"},
        {"name": "\t@TEST"},
        {"name": "{\n}"},
        {"name": "[rule]"},
        {"name": "a;b"},
        {"name": "\x00"},
        {"name": "bad\ud800"},
        {"id": "../../bad"},
        {"tag": "-bad"},
        {"unit": "%bad"},
        {"action": True},
        {"fc": 4, "write_fc": 6, "action": 1},
        {"action": 1},
        {"write_fc": 6},
        {"write_fc": True},
        {"action": 6},
        {"action": 8, "kind": "U64", "count": 4},
        {"action": 1, "kind": "U64", "count": 4, "write_fc": 16},
        {"sentinels": ["32768"]},
        {"sentinels": [True]},
        {"enum": {"x": 1, "y": 1}},
        {"enum": {"x": 32768}},
        {"scale_ref": "missing"},
        {"exponent": True},
        {"exponent": 11},
        {"scale_ref": "power"},
        {"fixed_value": 1},
        {"unexpected": 1},
        {"basis": None},
    ],
)
def test_reject_inconsistent_and_unsafe_fields(changes: dict[str, Any]) -> None:
    with pytest.raises(ValueError):
        plan_points([sample(**changes)])


@pytest.mark.parametrize("offset", range(4))
def test_counter_collision_checks_the_entire_parent(offset: int) -> None:
    counter = sample(kind="U64", count=4)
    other = sample(id="state", name="State", address=str(101 + offset), basis="one")
    with pytest.raises(ValueError, match="overlap"):
        plan_points([other, counter])
    other.update(address="105")
    assert [p.address for p in plan_points([other, counter])] == [100, 104]
    other.update(fc=4, address="101")
    assert [p.fc for p in plan_points([other, counter])] == [3, 4]


def test_reserved_intervals_and_synthetic_names() -> None:
    gap = sample(id="gap", name="Gap", excluded="reserved", address="101")
    assert len(plan_points([sample(), gap])) == 1
    with pytest.raises(ValueError, match="overlap"):
        plan_points([sample(kind="U32", count=2), gap])
    with pytest.raises(ValueError):
        plan_points([gap])
    with pytest.raises(ValueError):
        plan_points([sample(), sample(address="111")])
    with pytest.raises(ValueError):
        plan_points(
            [sample(kind="I64", count=4), sample(id="other", name="Power_HI", address="110")]
        )


def test_decimal_exponent_and_static_reference() -> None:
    scale = sample(id="sf", name="Scale", kind="sunssf", fixed_value=-2, unit="", address="123")
    point = sample(gain="2.5000", divisor="10", scale_ref="sf", offset="-4.00")
    power, sf = plan_points([scale, point])
    assert (power.factor, power.offset, sf.kind) == ("0.0025", "-4", "I16")
    assert plan_points([sample(exponent=-10)])[0].factor == "0.0000000001"
    assert plan_points([sample(gain="-2", offset="-0.000")])[0].offset == "0"
    for change in (
        {"fixed_value": -11},
        {"fixed_value": True},
        {"fixed_value": 32768},
        {"fixed_value": None},
        {"scale_ref": "power"},
        {"kind": "U16"},
    ):
        with pytest.raises(ValueError):
            plan_points([point, {**scale, **change}])


def test_write_and_coil_contracts() -> None:
    for fc, kind, width, write in [(1, "BITS", 1, 5), (3, "U16", 1, 6), (3, "U32", 2, 16)]:
        row = sample(fc=fc, kind=kind, count=width, action=1, write_fc=write, unit="")
        assert plan_points([row])[0].write_fc == write
        for wrong in {5, 6, 15, 16} - {write}:
            with pytest.raises(ValueError):
                plan_points([{**row, "write_fc": wrong}])
    for fc in (1, 2):
        assert plan_points([sample(fc=fc, kind="BITS", unit="")])[0].fc == fc
        with pytest.raises(ValueError):
            plan_points([sample(fc=fc)])


def test_wire_vectors_signed_and_unsigned() -> None:
    vectors = json.loads((Path(__file__).parents[1] / "benchmarks/cases/wire64.json").read_bytes())
    for vector in vectors:
        for order in ("ABCD", "CDAB", "BADC", "DCBA"):
            wire = vector[order]
            for kind, key in (("I64", "signed"), ("U64", "unsigned")):
                point = plan_points([sample(kind=kind, order=order, count=4, address="65532")])[0]
                assert decode_counter(point, int(wire[:8], 16), int(wire[8:], 16)) == int(
                    vector[key]
                )


def test_counter_scaling_and_sentinels() -> None:
    point = plan_points([sample(kind="I64", count=4, gain="0.01", unit="kWh")])[0]
    assert str(decode_counter(point, 4294967295, 4294967173)) == "-1.23"
    for value in (-1, True, 2**32):
        with pytest.raises(ValueError):
            decode_counter(point, 0, value)
    with pytest.raises(ValueError):
        decode_counter(point, 0, 1, ("1",))
    rng = random.Random(9384)
    for _ in range(1000):
        value = rng.randrange(-(2**63), 2**63)
        first, second = divmod(value % (2**64), 2**32)
        assert decode_counter(point, first, second) * 100 == value


@pytest.mark.parametrize(
    ("kind", "sentinels", "first", "second"),
    [
        ("acc64", [], 0, 0),
        ("acc64", [], 2**31, 0),
        ("acc64", [], 2**32 - 1, 2**32 - 1),
        ("U64", [str(2**64 - 1)], 2**32 - 1, 2**32 - 1),
        ("I64", [str(2**63 - 1)], 2**31 - 1, 2**32 - 1),
    ],
)
def test_unavailable_values_follow_parent_policy(
    kind: str, sentinels: list[str], first: int, second: int
) -> None:
    point = plan_points([sample(kind=kind, count=4, sentinels=sentinels)])[0]
    with pytest.raises(ValueError, match="Unavailable"):
        decode_counter(point, first, second)
    assert decode_counter(point, 0, 1) == 1


@pytest.mark.parametrize(
    "change",
    [
        {"tag": "P_AC", "unit": "Hz"},
        {"kind": "sunssf", "fixed_value": -2, "sentinels": ["-2"], "unit": ""},
    ],
)
def test_disputed_dimensions_or_unavailable_scale(change: dict[str, Any]) -> None:
    with pytest.raises(ValueError):
        plan_points([sample(**change)])
