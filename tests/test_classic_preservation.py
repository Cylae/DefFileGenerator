"""Conflicting Classic options must never hide omitted physical registers."""

from __future__ import annotations

import pytest

from DefFileGenerator.core.backends.webdyn_classic import WebdynClassicBackend
from DefFileGenerator.core.backends.webdyn_sunpm import WebdynSunPMBackend
from DefFileGenerator.core.compiler import CompileOptions, DefinitionCompiler
from DefFileGenerator.core.ir import ir_from_extracted_rows
from DefFileGenerator.webdynsun_ini import read_split_metadata, render_webdynsun_ini_from_rows


def _rows(kind: str) -> list[dict[str, str]]:
    return [
        dict(Address="20", Type="U64", RegisterType="3", Name="Energy", Action="4"),
        dict(Address="1", Type=kind, RegisterType="3", Name="Power", Action="4"),
    ]


def test_neighbor_swap_preserves_all_four_counter_words() -> None:
    rows = _rows("F32_W")
    ir = ir_from_extracted_rows(rows, manufacturer="Vendor", model="Meter")
    direct = WebdynClassicBackend().export(ir)
    compiled = DefinitionCompiler().compile_rows(
        rows, CompileOptions(emit_classic_ini=True, verify_loopback=True)
    )
    for content in (direct.primary_text, compiled.ini_content):
        assert content
        (pair,) = read_split_metadata(content)
        assert (pair["address"], pair["type"]) == (20, "U64")
        assert ";Power;8;1;" in content
    assert compiled.success and direct.success
    assert compiled.ini_skipped == []
    assert compiled.loopback and compiled.loopback["passed"]
    assert compiled.loopback["ini_signals_verified"] == 2


def test_unsupported_neighbor_cannot_remove_counter() -> None:
    rows = _rows("U8")
    ir = ir_from_extracted_rows(rows, manufacturer="Vendor", model="Meter")
    result = WebdynClassicBackend().export(ir)
    assert not result.success and not result.artifacts
    with pytest.raises(ValueError, match="incomplete"):
        DefinitionCompiler().compile_rows(rows, CompileOptions(emit_classic_ini=True))


def test_literal_labels_and_units_keep_balanced_brackets() -> None:
    content, skipped = render_webdynsun_ini_from_rows(
        [
            [
                "1",
                "3",
                "15",
                "U16",
                "",
                "[Energy storage] Capacity",
                "",
                "1",
                "0",
                "[-100,100] * cos(phi)",
                "4",
            ]
        ]
    )
    assert not skipped
    assert ";[Energy storage] Capacity;" in content
    assert ";[-100,100] * cos(phi);" in content


@pytest.mark.parametrize(
    "changes",
    [
        {"is_ocr": True, "needs_review": False},
        {"extraction_confidence": "NaN"},
        {"extraction_confidence": True},
        {"needs_review": True},
        {"Type": "no-such-type"},
    ],
)
def test_unresolved_ir_cannot_authorize_either_gateway(changes: dict[str, object]) -> None:
    rows = _rows("U16")
    ir = ir_from_extracted_rows(
        [rows[0], {**rows[1], **changes}], manufacturer="Vendor", model="Meter"
    )
    for backend in (WebdynClassicBackend(), WebdynSunPMBackend()):
        result = backend.export(ir)
        assert not result.success
        assert not result.artifacts


def test_conflicting_plc_space_blocks_explicit_fc() -> None:
    ir = ir_from_extracted_rows(
        [dict(Address="40001", Type="U16", RegisterType="4", Name="Power")],
        manufacturer="Vendor",
        model="Meter",
        address_convention="modicon5",
    )
    assert not ir.registers
    assert ir.unresolved_rows[0]["reason"] == "function_space_conflict"
