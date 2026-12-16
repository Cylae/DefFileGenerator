"""Deterministic seeded property-based tests for Modbus addressing, types, math, and INI export."""

from __future__ import annotations

import math
import random
from pathlib import Path

import pytest

from DefFileGenerator.def_gen import Generator, GeneratorConfig, run_generator
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini

_FIXED_WIDTH_WORDS: dict[str, int] = {
    "U8": 1,
    "I8": 1,
    "U16": 1,
    "I16": 1,
    "BITS": 1,
    "U32": 2,
    "I32": 2,
    "F32": 2,
    "IP": 2,
    "MAC": 3,
    "U64": 4,
    "I64": 4,
    "F64": 4,
    "IPV6": 8,
}


def test_property_address_bounds_and_register_widths() -> None:
    rng = random.Random(20261216)
    for _ in range(300):
        base_type, words = rng.choice(list(_FIXED_WIDTH_WORDS.items()))
        suffix = ""
        if base_type not in {"BITS", "IP", "IPV6", "MAC"}:
            suffix = rng.choice(["", "_W", "_B", "_WB"])
        dtype = f"{base_type}{suffix}"
        max_valid_start = 65536 - words
        valid_addr = rng.randint(0, max_valid_start)
        assert Generator.get_register_count(dtype, str(valid_addr)) == words
        if base_type == "BITS":
            bit_start = rng.randint(0, 15)
            bit_len = rng.randint(1, 16 - bit_start)
            assert Generator.validate_address(f"{valid_addr}_{bit_start}_{bit_len}", dtype) is True
            assert Generator.validate_address(f"{valid_addr}_15_2", dtype) is False
        elif base_type in {"U8", "I8"}:
            half = rng.choice(["0", "1"])
            assert Generator.validate_address(f"{valid_addr}_{half}", dtype) is True
            assert Generator.validate_address(f"{valid_addr}_2", dtype) is False
        else:
            assert Generator.validate_address(str(valid_addr), dtype) is True

        # Overflow past 65535 must always be rejected
        if words > 1:
            overflow_addr = 65536 - words + 1
            assert Generator.validate_address(str(overflow_addr), dtype) is False
        assert Generator.validate_address("65536", dtype) is False
        assert Generator.validate_address("-1", dtype) is False


def test_property_hex_and_string_raw_lengths() -> None:
    rng = random.Random(987654)
    for _ in range(250):
        addr = rng.randint(0, 65500)
        hex_fmt = rng.choice([f"0x{addr:04X}", f"0x{addr:x}", f"{addr:04X}h"])
        norm = Generator.normalize_address_val(hex_fmt)
        assert norm == str(addr)

        byte_len = rng.randint(1, 32)
        expected_words = (byte_len + 1) // 2
        assert Generator.get_register_count("STRING", f"{addr}_{byte_len}") == expected_words
        assert Generator.get_register_count(f"STR{byte_len}", str(addr)) == expected_words
        if byte_len % 2 == 0 and addr + expected_words - 1 <= 65535:
            assert Generator.validate_address(f"{addr}_{byte_len}", "RAW") is True
        elif byte_len % 2 == 1:
            assert Generator.validate_address(f"{addr}_{byte_len}", "RAW") is False


def test_property_csv_sanitization_blocks_formulas_preserves_signed_numbers() -> None:
    rng = random.Random(424242)
    for _ in range(250):
        num = rng.uniform(-10000.0, 10000.0)
        if not math.isfinite(num):
            continue
        formatted = f"{num:.6f}"
        assert Generator.sanitize_csv_field(formatted) == formatted

    for prefix in ("=", "+", "-", "@", "|", "%", "\uff1d", "\uff0b", "\uff0d", "\uff20"):
        payload = f"{prefix}CMD|calc"
        sanitized = Generator.sanitize_csv_field(payload)
        assert sanitized.startswith("'")


@pytest.mark.parametrize("seed", [1, 2, 3])
def test_property_sunpm_generation_and_ini_determinism(tmp_path: Path, seed: int) -> None:
    rng = random.Random(seed * 1000)
    rows: list[dict[str, str]] = []
    addr = 100
    for idx in range(25):
        dtype = rng.choice(["U16", "I16", "U32", "I32", "F32", "U32_W"])
        words = Generator.get_register_count(dtype, str(addr))
        rows.append(
            {
                "Address": str(addr),
                "Function": rng.choice(["3", "4"]),
                "Type": dtype,
                "Name": f"Signal {idx}",
                "Unit": rng.choice(["W", "V", "A", "Hz", "kWh"]),
                "Factor": rng.choice(["1", "0.1", "0.01", "1e-07"]),
                "Offset": rng.choice(["0", "-40"]),
                "Action": rng.choice(["4", "9"]),
            }
        )
        addr += words + rng.randint(0, 2)

    out_a = tmp_path / "a" / f"MET_Prop_Test{seed}.csv"
    out_b = tmp_path / "b" / f"MET_Prop_Test{seed}.csv"
    ini_a = tmp_path / "a" / f"MET_Prop_Test{seed}.ini"
    ini_b = tmp_path / "b" / f"MET_Prop_Test{seed}.ini"
    out_a.parent.mkdir(parents=True, exist_ok=True)
    out_b.parent.mkdir(parents=True, exist_ok=True)

    cfg_a = GeneratorConfig(
        output=str(out_a), category="Meter", manufacturer="Prop", model=f"Test{seed}"
    )
    cfg_b = GeneratorConfig(
        output=str(out_b), category="Meter", manufacturer="Prop", model=f"Test{seed}"
    )
    assert run_generator(cfg_a, input_data=rows)
    assert run_generator(cfg_b, input_data=rows)
    assert out_a.read_bytes() == out_b.read_bytes()

    ok_p, issues_p = verify_file_pillars(out_a, strict_crlf=True)
    assert ok_p, issues_p

    ok_ini_a, issues_ini_a = convert_sunpm_csv_to_webdynsun_ini(out_a, ini_a)
    ok_ini_b, issues_ini_b = convert_sunpm_csv_to_webdynsun_ini(out_b, ini_b)
    assert ok_ini_a and ok_ini_b, (issues_ini_a, issues_ini_b)
    assert ini_a.read_bytes() == ini_b.read_bytes()
    ok_v, v_issues = verify_webdynsun_ini(ini_a)
    assert ok_v, v_issues
