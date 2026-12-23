"""Fronius Complete Map to Webdyn conversion, anchored in the archived workbooks."""

from __future__ import annotations

import hashlib
import shutil
from pathlib import Path

import openpyxl
import pytest

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.vendors.fronius_maps import FroniusMapEngine, _read_map

ROOT = Path(__file__).resolve().parents[1]
FIRST = "Gen24_Primo_Symo_Inverter_Register_Map_Float.xlsx"


@pytest.fixture(scope="module")
def maps():
    return {
        model: {reg.name: reg for reg in regs}
        for model, (_, _, regs) in FroniusMapEngine.get_model_definitions(ROOT).items()
    }


def test_wire_profiles_are_unique_and_read_only(maps):
    assert len(maps) == 26
    wire_maps = set()
    for profile in maps.values():
        addresses = set()
        for reg in profile.values():
            assert reg.fc == "3" and reg.action == "4"
            assert reg.unit == reg.unit.strip()
            start = int(reg.address.split("_")[0])
            words = set(
                range(start, start + Generator.get_register_count(reg.data_type, reg.address))
            )
            assert addresses.isdisjoint(words)
            addresses.update(words)
        wire_maps.add(tuple((r.address, r.data_type, r.coef_a) for r in profile.values()))
    assert len(wire_maps) == 26


def test_argeno_smart_meter_sensor_and_string_profiles(maps):
    meter_1ph = maps["Smart_Meter_1Ph_Float"]
    meter_3ph = maps["Smart_Meter_3Ph_Float"]
    assert "M211_AphA" in meter_1ph and "M211_AphB" not in meter_1ph
    assert "M213_AphB" in meter_3ph and meter_3ph["M213_Hz"].data_type == "F32"

    sensor = maps["IG_Sensor_Card_SunSpec"]
    assert sensor["M302_GHI"].unit == "W / m2"
    assert sensor["M302_GHI"].tag == "GHI"
    assert sensor["M303_TmpBOM"].coef_a == "0.100000"
    assert sensor["M303_TmpBOM"].tag == "TEMP_MOD"
    assert sensor["M307_TmpAmb"].coef_a == "0.100000"
    assert sensor["M307_TmpAmb"].tag == "TEMP_AMB"
    assert sensor["M307_WndSpd"].tag == "WIND_SPEED"

    string_ctrl = maps["IG_String_Control_SunSpec"]
    assert string_ctrl["M403_InDCA_1"].coef_a == "0.001000"
    assert string_ctrl["M403_InDCA_5"].address != string_ctrl["M403_InDCA_1"].address

    argeno_int = maps["Argeno_SunSpec_IntSF"]
    argeno_der = maps["Argeno_DER_700"]
    assert argeno_int["M103_W"].address == "40084"
    assert argeno_int["M160_MPPT1_DCA"].tag == "I_DC_MPPT_1"
    assert "M701_TotWhInj_Hi" in argeno_der and "M701_TotWhInj_Lo" in argeno_der
    assert "M123_OutPFSet" in maps["Argeno_Controls"]


def test_gen24_pdu_addressing_phase_and_scaling(maps):
    primo = maps["Gen24_Primo_Float"]
    symo = maps["Gen24_Symo_IntSF"]
    assert primo["SunS"].address == "40000"
    assert primo["M1_Mn"].address == "40004_32"
    assert "M1_Opt" not in primo and "M111_AphB" not in primo
    assert (primo["M111_W"].address, primo["M111_W"].data_type) == ("40091", "F32")
    assert symo["M103_AphB"].address == "40073"
    assert (symo["M103_W"].address, symo["M103_W"].data_type) == ("40083", "I16")
    assert symo["M103_W"].coef_a == "1.000000"
    assert symo["M103_W_SF"].data_type == "I16"
    assert symo["M103_Hz"].coef_a == "0.010000"
    assert symo["M103_PhVphA"].coef_a == "0.100000"
    assert symo["M120_WRtg"].coef_a == "10.000000"
    assert symo["M122_ActWh_Hi"].address == "40186"
    assert symo["M122_ActWh_Lo"].address == "40188"
    assert "M103_DCA" not in symo and "M103_DCA_SF" not in symo
    assert "M160_DCA_SF" in symo
    assert "M103_DCA" in maps["Tauro_ECO_IntSF"]
    assert "M123_Conn" not in symo
    assert maps["SunSpec_Controls_IntSF"]["M123_OutPFSet"].coef_a == "0.001000"


@pytest.mark.parametrize(
    ("family", "address"),
    [("Gen24_Primo_Symo", 40351), ("Verto_3MPPT", 40371), ("Verto_4MPPT", 40391)],
)
def test_storage_ports_are_separate_from_pv_modules(maps, family, address):
    for fmt, offset in (("IntSF", 0), ("Float", 10)):
        battery = maps[f"{family}_Storage_{fmt}"]
        assert battery["M124_ChaState"].address == str(address + offset)
        assert battery["M124_ChaState"].coef_a == "0.010000"
        assert not any("MPPT" in reg.tag for reg in battery.values())
        assert battery["M160_Charge_DCA"].address == str(address + offset - 39)
        assert battery["M160_Discharge_DCA"].address == str(address + offset - 19)
        assert "M124_InBatV" not in battery


def test_unverified_workbook_does_not_replace_outputs(tmp_path):
    source = tmp_path / "sources"
    folder = source / "Fronius"
    folder.mkdir(parents=True)
    shutil.copyfile(ROOT / "sources/MANIFEST.json", source / "MANIFEST.json")
    (folder / FIRST).write_bytes(b"changed")
    out = tmp_path / "out"
    with pytest.raises(ValueError, match="Unverified Fronius source"):
        FroniusMapEngine.generate_all(tmp_path, output_root=out)
    assert not out.exists()


def test_broken_model_length_rejected_even_with_matching_hash(tmp_path):
    original = ROOT / "sources" / "Fronius" / FIRST
    workbook = openpyxl.load_workbook(original)
    workbook["Complete Map"]["K8"] = 66  # Next model still starts at 40070.
    altered = tmp_path / FIRST
    workbook.save(altered)
    workbook.close()
    with pytest.raises(ValueError, match="Invalid SunSpec chain at 40070"):
        _read_map(altered, hashlib.sha256(altered.read_bytes()).hexdigest())
