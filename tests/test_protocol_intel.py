"""Tests for protocol intelligence helpers."""

import pytest

from DefFileGenerator.core.protocol_intel import (
    apply_byte_order,
    canonicalize_unit,
    extract_embedded_unit,
    parse_scaling_expression,
    resolve_modicon_address,
)


def test_modicon5_holding() -> None:
    assert resolve_modicon_address(40001) == (0, "Holding")


def test_modicon6_input() -> None:
    assert resolve_modicon_address(300010, "modicon6") == (9, "Input")


def test_plain_address_untouched() -> None:
    assert resolve_modicon_address(100) == (100, None)


def test_bad_convention() -> None:
    with pytest.raises(ValueError):
        resolve_modicon_address(1, "x")


def test_byte_order() -> None:
    assert apply_byte_order("F32", "CDAB") == "F32_W"
    assert apply_byte_order("F32_WB", "ABCD") == "F32"
    with pytest.raises(ValueError):
        apply_byte_order("F32", "zz")


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("x0.1", (0.1, 0.0)),
        ("/10", (0.1, 0.0)),
        ("10^-2", (0.01, 0.0)),
        ("raw * 0.1 - 40", (0.1, -40.0)),
        ("0.1 V", (0.1, 0.0)),
    ],
)
def test_scaling(text: str, expected: tuple[float, float]) -> None:
    got = parse_scaling_expression(text)
    assert got is not None
    assert got == pytest.approx(expected)


@pytest.mark.parametrize("text", ["abc", "/0", "x0"])
def test_scaling_rejects(text: str) -> None:
    assert parse_scaling_expression(text) is None


def test_units() -> None:
    assert extract_embedded_unit("Voltage (V)") == ("Voltage", "V")
    assert canonicalize_unit("volts") == "V"
