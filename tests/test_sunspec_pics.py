"""Regression tests for the multi-vendor SunSpec PICS compiler."""

from __future__ import annotations

from pathlib import Path

import pytest

from DefFileGenerator.def_gen import _PLACEHOLDER_NAME, Generator
from DefFileGenerator.knowledge_miner import is_canonical_sunpm_tag
from DefFileGenerator.vendors.sunspec_pics import PICS_SPECS, SunSpecPicsEngine

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture(scope="module")
def pics_models():
    return SunSpecPicsEngine.get_model_definitions(ROOT)


def test_all_17_pics_profiles_compile_cleanly_without_overlaps_or_placeholders(pics_models):
    assert len(pics_models) == len(PICS_SPECS) == 17
    wire_maps = set()
    for key, (category, filename, regs) in pics_models.items():
        assert category == "Inverter"
        assert filename.endswith(".csv")
        assert regs, key
        occupied: set[int] = set()
        for reg in regs:
            assert reg.fc == "3" and reg.action == "4"
            assert not _PLACEHOLDER_NAME.fullmatch(reg.name.strip()), (key, reg.name)
            assert not reg.tag or is_canonical_sunpm_tag(reg.tag), (key, reg.tag)
            start = int(reg.address.split("_")[0])
            words = set(
                range(start, start + Generator.get_register_count(reg.data_type, reg.address))
            )
            assert occupied.isdisjoint(words), (key, reg.address, reg.name)
            occupied.update(words)
        wire_maps.add(tuple((r.address, r.data_type, r.coef_a) for r in regs))
    assert len(wire_maps) == 17


def test_sma_one_based_shift_and_fixed_scale_factors(pics_models):
    sma = {r.name: r for r in pics_models["SMA/CORE2_STP_110_60_SunSpec"][2]}
    assert sma["M1_ID"].address == "40002"
    assert sma["M1_Mn"].address == "40004_32"
    assert sma["M103_ID"].address == "40070"
    assert sma["M103_A"].coef_a == "0.100000"
    assert sma["M103_A"].tag == "I_AC"

    abb_str = {r.name: r for r in pics_models["ABB/PVS_100_120_Strings"][2]}
    assert abb_str["M403_DCAMax"].coef_a == "0.100000"
    assert "M403_DCV" not in abb_str  # unimplemented in PVS-100/120 PICS
