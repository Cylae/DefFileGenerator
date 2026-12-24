"""Tests for protocol intelligence helpers and Generator protocol-intel integration."""

from __future__ import annotations

import csv
from pathlib import Path

import pytest

from DefFileGenerator.core.protocol_intel import (
    apply_byte_order,
    canonicalize_unit,
    extract_embedded_unit,
    parse_scaling_expression,
    register_sort_key,
    resolve_modicon_address,
    resolve_modicon_address_str,
)
from DefFileGenerator.def_gen import Generator, GeneratorConfig, run_generator


@pytest.mark.parametrize(
    ("raw", "conv", "expected"),
    [
        (40001, "auto", (0, "Holding")),
        (30005, "auto", (4, "Input")),
        (10001, "auto", (0, "Discrete")),
        (40001, "modicon5", (0, "Holding")),
        (300010, "modicon6", (9, "Input")),
        (465536, "auto", (65535, "Holding")),
        (100, "auto", (100, None)),
        (20001, "auto", (20001, None)),
        (1, "one_based", (0, None)),
        (40001, "none", (40001, None)),
    ],
)
def test_modicon_addresses(raw: int, conv: str, expected: tuple[int, str | None]) -> None:
    assert resolve_modicon_address(raw, conv) == expected


def test_modicon_str_preserves_suffixes() -> None:
    assert resolve_modicon_address_str("40001_0_16", "modicon5") == ("0_0_16", "Holding")
    assert resolve_modicon_address_str("30005_8", "auto") == ("4_8", "Input")
    assert resolve_modicon_address_str("40000", "none") == ("40000", None)


def test_bad_convention() -> None:
    with pytest.raises(ValueError):
        resolve_modicon_address(1, "invalid")
    with pytest.raises(ValueError):
        resolve_modicon_address_str("40001", "invalid")


def test_byte_order_and_normalize_type() -> None:
    assert apply_byte_order("F32", "CDAB") == "F32_W"
    assert apply_byte_order("F32", "BADC") == "F32_B"
    assert apply_byte_order("F32", "DCBA") == "F32_WB"
    assert apply_byte_order("F32_WB", "ABCD") == "F32"
    assert apply_byte_order("F32_W", "DCBA", override=False) == "F32_W"
    assert apply_byte_order("U16", "CDAB") == "U16"
    assert apply_byte_order("U16", "BADC") == "U16_B"
    with pytest.raises(ValueError):
        apply_byte_order("F32", "zz")

    # normalize_type byte-order tokens + backward compat for big endian
    assert Generator.normalize_type("float32 big endian") == "F32_WB"
    assert Generator.normalize_type("F64 big endian") == "F64_WB"
    assert Generator.normalize_type("float32 abcd") == "F32"
    assert Generator.normalize_type("float32 big endian abcd") == "F32"
    assert Generator.normalize_type("float32 cdab") == "F32_W"
    assert Generator.normalize_type("u32 low word first") == "U32_W"
    assert Generator.normalize_type("u32 badc") == "U32_B"
    assert Generator.normalize_type("float32 dcba") == "F32_WB"
    assert Generator.normalize_type("float32 little endian") == "F32_WB"


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("x0.1", (0.1, 0.0)),
        ("×0.01", (0.01, 0.0)),
        ("/10", (0.1, 0.0)),
        ("÷100", (0.01, 0.0)),
        ("1/10", (0.1, 0.0)),
        ("1:10", (0.1, 0.0)),
        ("10^-2", (0.01, 0.0)),
        ("10**-3", (0.001, 0.0)),
        ("raw * 0.1 - 40", (0.1, -40.0)),
        ("raw / 10 - 273.15", (0.1, -273.15)),
        ("(raw - 400) / 10", (0.1, -40.0)),
        ("(raw + 100) * 0.1", (0.1, 10.0)),
        ("0.1 V", (0.1, 0.0)),
        ("0.1 °C", (0.1, 0.0)),
        ("0.1 W/m²", (0.1, 0.0)),
    ],
)
def test_scaling(text: str, expected: tuple[float, float]) -> None:
    got = parse_scaling_expression(text)
    assert got is not None
    assert got == pytest.approx(expected)


@pytest.mark.parametrize("text", ["abc", "/0", "x0", "1/0", "10^999", ""])
def test_scaling_rejects(text: str) -> None:
    assert parse_scaling_expression(text) is None


def test_units_and_extraction_guards() -> None:
    assert extract_embedded_unit("Voltage (V)") == ("Voltage", "V")
    assert extract_embedded_unit("Ambient Temp [degC]") == ("Ambient Temp", "°C")
    assert extract_embedded_unit("Phase Voltage (L1)") == ("Phase Voltage (L1)", "")
    assert extract_embedded_unit("Total Energy (Total)") == ("Total Energy (Total)", "")
    assert extract_embedded_unit("PV String (A)") == ("PV String (A)", "")

    assert canonicalize_unit("volts") == "V"
    assert canonicalize_unit("degC") == "°C"
    assert canonicalize_unit("ohm") == "Ω"
    assert canonicalize_unit("mW") == "mW"
    assert canonicalize_unit("MW") == "MW"


def test_register_sort_key() -> None:
    rows = [
        {"Info1": "4", "Info2": "10", "Name": "B"},
        {"Info1": "3", "Info2": "20_8_4", "Name": "C"},
        {"Info1": "3", "Info2": "20_0_8", "Name": "A"},
        {"Info1": "1", "Info2": "5", "Name": "D"},
    ]
    ordered = [r["Name"] for r in sorted(rows, key=register_sort_key)]
    assert ordered == ["D", "A", "C", "B"]


def test_generator_process_rows_protocol_intel_e2e(tmp_path: Path) -> None:
    rows = [
        {
            "RegisterType": "",
            "Address": "40020",
            "Type": "F32",
            "Name": "Grid Power (kW)",
            "Factor": "x0.1",
            "Unit": "",
            "Action": "4",
        },
        {
            "RegisterType": "Input",
            "Address": "30005",
            "Type": "I16",
            "Name": "Cell Temp [degC]",
            "Factor": "raw * 0.1 - 40",
            "Unit": "",
            "Action": "4",
        },
        # Duplicate of 30005 (offset 4) -> should be dropped under deduplicate_policy="drop"
        {
            "RegisterType": "Input",
            "Address": "30005",
            "Type": "I16",
            "Name": "Duplicate Temp",
            "Tag": "DUP_TEMP",
            "Factor": "1",
            "Unit": "C",
            "Action": "4",
        },
        # Explicit row suffix should be preserved when byte_order="CDAB" (override=False)
        {
            "RegisterType": "Holding",
            "Address": "40010",
            "Type": "U32_WB",
            "Name": "Energy Total",
            "Factor": "/10",
            "Unit": "kwh",
            "Action": "4",
        },
    ]

    out_csv = tmp_path / "intel_out.csv"
    cfg = GeneratorConfig(
        output=str(out_csv),
        manufacturer="TestMfg",
        model="IntelX",
        address_convention="modicon5",
        byte_order="CDAB",
        sort_registers=True,
        deduplicate_policy="drop",
        canonicalize_units=True,
        extract_units_from_name=True,
        strict_validation=True,
    )
    assert run_generator(cfg, input_data=rows) is True

    parsed = list(csv.reader(out_csv.read_text(encoding="utf-8").splitlines(), delimiter=";"))
    assert len(parsed) == 4  # header + 3 non-duplicate rows
    data = parsed[1:]
    # Sorted: FC3 addr 9 (Energy Total), FC3 addr 19 (Grid Power), FC4 addr 4 (Cell Temp)
    assert data[0][1:6] == ["3", "9", "U32_WB", "", "Energy Total"]
    assert data[0][7] == "0.100000"
    assert data[0][9] == "kWh"

    assert data[1][1:6] == ["3", "19", "F32_W", "", "Grid Power"]
    assert data[1][7] == "0.100000"
    assert data[1][9] == "kW"

    assert data[2][1:6] == ["4", "4", "I16", "", "Cell Temp"]
    assert data[2][7:10] == ["0.100000", "-40.000000", "°C"]


def test_generator_deduplicate_strict_raises() -> None:
    gen = Generator()
    rows = [
        {"RegisterType": "3", "Address": "10", "Type": "U16", "Name": "A", "Action": "4"},
        {"RegisterType": "3", "Address": "10", "Type": "U16", "Name": "B", "Action": "4"},
    ]
    with pytest.raises(ValueError, match="Duplicate or overlapping"):
        list(gen.process_rows(rows, deduplicate_policy="strict"))
