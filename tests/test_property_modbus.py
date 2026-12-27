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


def test_hypothesis_address_types_and_modicon_invariants() -> None:
    """Hypothesis property tests for address widths, Modicon offsets, byte order, and CSV safety."""
    from hypothesis import given, settings
    from hypothesis import strategies as st

    from DefFileGenerator.core.protocol_intel import apply_byte_order, resolve_modicon_address

    @settings(max_examples=60, deadline=None)
    @given(
        dtype_words=st.sampled_from(list(_FIXED_WIDTH_WORDS.items())),
        suffix=st.sampled_from(["", "_W", "_B", "_WB"]),
        addr_frac=st.floats(min_value=0.0, max_value=1.0, allow_nan=False, allow_infinity=False),
    )
    def _check_bounds(dtype_words: tuple[str, int], suffix: str, addr_frac: float) -> None:
        base_type, words = dtype_words
        eff_suffix = "" if base_type in {"BITS", "IP", "IPV6", "MAC"} else suffix
        dtype = f"{base_type}{eff_suffix}"
        max_start = 65536 - words
        addr = int(addr_frac * max_start)
        assert Generator.get_register_count(dtype, str(addr)) == words
        if base_type == "BITS":
            assert Generator.validate_address(f"{addr}_0_16", dtype) is True
            assert Generator.validate_address(f"{addr}_1_16", dtype) is False
        elif base_type in {"U8", "I8"}:
            assert Generator.validate_address(f"{addr}_0", dtype) is True
            assert Generator.validate_address(f"{addr}_2", dtype) is False
        else:
            assert Generator.validate_address(str(addr), dtype) is True
        if words > 1:
            assert Generator.validate_address(str(65536 - words + 1), dtype) is False

    _check_bounds()

    @settings(max_examples=50, deadline=None)
    @given(
        offset_reg=st.integers(min_value=1, max_value=9999),
        space_base=st.sampled_from(
            [
                ("Coil", 1),
                ("Discrete", 10001),
                ("Holding", 40001),
                ("Input", 30001),
            ]
        ),
        byte_order=st.sampled_from(["ABCD", "CDAB", "BADC", "DCBA"]),
    )
    def _check_modicon_and_endian(
        offset_reg: int, space_base: tuple[str, int], byte_order: str
    ) -> None:
        expected_space, base = space_base
        modicon_addr = base + offset_reg - 1
        resolved_addr, resolved_space = resolve_modicon_address(modicon_addr, "modicon5")
        assert resolved_addr == offset_reg - 1
        assert resolved_space == expected_space
        applied = apply_byte_order("U32", byte_order)
        expected = {"ABCD": "U32", "CDAB": "U32_W", "BADC": "U32_B", "DCBA": "U32_WB"}[byte_order]
        assert applied == expected

    _check_modicon_and_endian()


def test_hypothesis_ir_csv_ini_loopback_roundtrip(tmp_path: Path) -> None:
    """Hypothesis round-trip across IR v3 <-> WebdynSunPM CSV <-> Classic INI <-> VirtualModbusServer."""
    from hypothesis import given, settings
    from hypothesis import strategies as st

    from DefFileGenerator.core.backends.base import BackendContext
    from DefFileGenerator.core.backends.webdyn_sunpm import WebdynSunPMBackend
    from DefFileGenerator.core.ir import IRModel, ir_from_csv_text, ir_from_extracted_rows
    from DefFileGenerator.virtual_lab.modbus_sim import (
        VirtualModbusServer,
        verify_definition_loopback,
    )

    row_strategy = st.lists(
        st.tuples(
            st.sampled_from(["3", "4"]),
            st.sampled_from(["U16", "I16", "U32", "I32", "F32", "U32_W"]),
            st.sampled_from(["1", "0.1", "0.01"]),
            st.sampled_from(["0", "-10", "5"]),
            st.sampled_from(["W", "V", "A", "Hz"]),
            st.sampled_from(["4", "9"]),
        ),
        min_size=2,
        max_size=8,
    )

    backend = WebdynSunPMBackend()
    counter = 0

    with VirtualModbusServer() as server:

        @settings(max_examples=20, deadline=None)
        @given(spec_list=row_strategy)
        def _check_roundtrip(spec_list: list[tuple[str, str, str, str, str, str]]) -> None:
            nonlocal counter
            counter += 1
            addr = 100
            raw_rows: list[dict[str, str]] = []
            for idx, (fc, dtype, factor, offset, unit, action) in enumerate(spec_list):
                words = Generator.get_register_count(dtype, str(addr))
                raw_rows.append(
                    {
                        "RegisterType": fc,
                        "Address": str(addr),
                        "Type": dtype,
                        "Name": f"Sig_{idx}",
                        "Tag": f"SIG_{idx}",
                        "Factor": factor,
                        "Offset": offset,
                        "Unit": unit,
                        "Action": action,
                    }
                )
                addr += words

            ir = ir_from_extracted_rows(
                raw_rows,
                manufacturer="HypoMfg",
                model=f"Model{counter}",
                category="Meter",
                address_convention="none",
            )
            restored_ir = IRModel.from_json(ir.to_json())
            assert restored_ir == ir

            result = backend.export(ir, BackendContext(filename_stem=f"MET_Hypo_M{counter}"))
            assert result.success, result.diagnostics
            csv_text = result.artifacts[0].content

            ir_from_csv = ir_from_csv_text(csv_text)
            assert len(ir_from_csv.registers) == len(ir.registers)
            assert [r.address for r in ir_from_csv.registers] == [r.address for r in ir.registers]
            assert [r.webdyn_type() for r in ir_from_csv.registers] == [
                r.webdyn_type() for r in ir.registers
            ]

            case_dir = tmp_path / f"case_{counter}"
            case_dir.mkdir(parents=True, exist_ok=True)
            csv_path = case_dir / f"MET_Hypo_M{counter}.csv"
            ini_path = case_dir / f"MET_Hypo_M{counter}.ini"
            csv_path.write_bytes(csv_text.encode("utf-8"))

            ok_p, p_issues = verify_file_pillars(csv_path, strict_crlf=True)
            assert ok_p, p_issues

            ok_ini, ini_issues = convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path)
            assert ok_ini, ini_issues
            ok_v, v_issues = verify_webdynsun_ini(ini_path)
            assert ok_v, v_issues

            loopback = verify_definition_loopback(
                csv_path,
                ini_path,
                max_registers=50,
                server=server,
                unit_id=1,
            )
            assert loopback["passed"], loopback["mismatches"]

        _check_roundtrip()


def test_pythonhashseed_determinism_across_subprocesses(tmp_path: Path) -> None:
    """Verify PYTHONHASHSEED=1 vs PYTHONHASHSEED=42 yields byte-identical CSV, INI, and IR JSON."""
    import os
    import subprocess
    import sys

    src_csv = tmp_path / "input.csv"
    src_csv.write_text(
        "RegisterType,Address,Type,Name,Tag,Factor,Offset,Unit,Action\n"
        "3,40001,U16,Active Power,P_AC,1,0,W,4\n"
        "3,40002,F32_W,Grid Voltage,U_AC_1,0.1,0,V,4\n"
        "4,30010,U32,Total Energy,E_TOT,0.01,0,kWh,4\n",
        encoding="utf-8",
    )

    script = (
        "import sys; from pathlib import Path; "
        "from DefFileGenerator.core.compiler import CompileOptions, DefinitionCompiler; "
        "out_dir = Path(sys.argv[2]); out_dir.mkdir(parents=True, exist_ok=True); "
        "res = DefinitionCompiler().compile_file("
        "Path(sys.argv[1]), "
        "CompileOptions(manufacturer='Det', model='Test', category='Meter', "
        "address_convention='modicon5', emit_classic_ini=True), "
        "output_csv=out_dir / 'MET_Det_Test.csv', "
        "output_ini=out_dir / 'MET_Det_Test.ini'); "
        "assert res.success and res.ir_model is not None; "
        "(out_dir / 'ir.json').write_text(res.ir_model.to_json(), encoding='utf-8')"
    )

    repo_root = Path(__file__).resolve().parents[1]
    for seed in ("1", "42"):
        env = os.environ.copy()
        env["PYTHONHASHSEED"] = seed
        env["PYTHONPATH"] = str(repo_root)
        proc = subprocess.run(
            [sys.executable, "-c", script, str(src_csv), str(tmp_path / f"seed_{seed}")],
            cwd=str(repo_root),
            env=env,
            capture_output=True,
            text=True,
            timeout=60,
        )
        assert proc.returncode == 0, f"Seed {seed} failed: {proc.stderr}"

    for fname in ("MET_Det_Test.csv", "MET_Det_Test.ini", "ir.json"):
        bytes_1 = (tmp_path / "seed_1" / fname).read_bytes()
        bytes_42 = (tmp_path / "seed_42" / fname).read_bytes()
        assert bytes_1 == bytes_42, f"PYTHONHASHSEED drift detected in {fname}"
