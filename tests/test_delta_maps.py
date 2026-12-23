"""Regression cases for the archived Delta SunSpec conformance statements."""

from __future__ import annotations

from pathlib import Path

import pytest

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.knowledge_miner import is_canonical_sunpm_tag
from DefFileGenerator.vendors.delta_maps import PROFILE_SOURCES, DeltaMapEngine, _registers

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture(scope="module")
def maps():
    return {
        model: {reg.name: reg for reg in regs}
        for model, (_, _, regs) in DeltaMapEngine.get_model_definitions(ROOT).items()
    }


def test_delta_distinct_wire_maps_and_source_coverage(maps):
    assert set(maps) == set(PROFILE_SOURCES)
    assert len({name for names in PROFILE_SOURCES.values() for name in names}) == 9
    wire = set()
    for profile in maps.values():
        end = 40002
        for reg in profile.values():
            assert reg.fc == "3" and reg.action == "4"
            assert not reg.tag or is_canonical_sunpm_tag(reg.tag)
            addr = int(reg.address.split("_")[0])
            assert addr >= end
            end = addr + Generator.get_register_count(reg.data_type, reg.address)
        wire.add(tuple((r.address, r.data_type, r.coef_a) for r in profile.values()))
    assert len(wire) == len(maps) == 14


def test_delta_common_alignment_and_model_specific_support(maps):
    small = maps["M15A_M30A_Flex_SunSpec"]
    large = maps["M100A_280_SunSpec"]
    assert small["M1_Mn"].address == "40004_32"
    assert small["M103_ID"].address == "40070"
    assert small["M103_AphA"].address == "40073"
    assert "M103_A" not in small and "M103_PPVphAB" not in small
    assert "M103_WH" not in small
    assert large["M103_PPVphAB"].address == "40077"
    assert large["M103_WH"].data_type == "U32"
    assert large["M103_W"].address == "40084"
    assert large["M103_W"].data_type == "I16"
    assert large["M103_W"].coef_a == "100.000000"
    assert large["M103_TmpCab"].coef_a == "1.000000"
    assert "M103_Tmp_SF" not in large
    assert large["M122_Ris"].coef_a == "1000.000000"


def test_delta_mppt_position_tracks_intervening_models(maps):
    assert maps["RPI_M30A_SunSpec"]["M160_ID"].address == "40976"
    assert maps["RPI_M50A_SunSpec"]["M160_ID"].address == "40852"
    assert maps["M70A_SunSpec"]["M160_ID"].address == "40728"
    assert maps["M70A_SunSpec"]["M160_DCW_6"].coef_a == "1.000000"
    assert maps["M70A_Flex_SunSpec"]["M160_DCW_6"].coef_a == "10.000000"
    assert maps["M100A_280_SunSpec"]["M160_DCW_8"].tag == "P_DC_MPPT_8"


def test_string_and_control_readback_slices(maps):
    assert maps["M15A_Flex_Strings"]["M401_InDCA_4"].address == "40843"
    assert "M401_InDCA_5" not in maps["M15A_Flex_Strings"]
    current = maps["M30A_Flex_Strings"]["M401_InDCA_6"]
    assert (current.address, current.data_type, current.coef_a) == ("40859", "I16", "0.010000")
    assert maps["M_Series_Controls"]["M123_OutPFSet"].coef_a == "0.001000"
    assert maps["RPI_M50A_Controls"]["M123_OutPFSet"].coef_a == "0.010000"
    assert "M123_VArPct_Mod" not in maps["RPI_M50A_Controls"]


@pytest.mark.parametrize("value", [False, float("inf"), 99, -99, "0"])
def test_invalid_scale_is_not_an_identity_factor(value):
    rows = [
        (40070, "ID", None, None, 103, None, None),
        (40071, "L", None, None, 50, None, None),
        (40085, "W_SF", None, None, value, "R", None),
    ]
    with pytest.raises(ValueError, match="Invalid scale at 40085"):
        _registers(103, rows, [])


def test_unknown_support_status_is_rejected():
    rows = [
        (40070, "ID", None, None, 103, None, None),
        (40071, "L", None, None, 50, None, None),
        (40108, "Operating State (St)", None, None, "unknown", "R", None),
    ]
    schema = [
        (offset, None, 1, name, None, "Y", None, "uint16", None, None, "R")
        for offset, name in ((0, "ID"), (1, "L"), (38, "St"))
    ]
    with pytest.raises(ValueError, match="Ambiguous support at 40108"):
        _registers(103, rows, schema)
