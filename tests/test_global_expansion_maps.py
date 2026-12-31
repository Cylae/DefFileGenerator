"""Tests for Global Expansion (Waves 1-3) certified vendor definitions."""

from __future__ import annotations

import csv
import hashlib
from pathlib import Path

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.vendors.global_expansion_maps import (
    GLOBAL_EXPANSION_SPECS,
    GlobalExpansionEngine,
)
from DefFileGenerator.virtual_lab.modbus_sim import (
    EquipmentUnit,
    VirtualModbusServer,
    poll_sunpm_csv,
    poll_webdynsun_ini,
)
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini
from tests.test_independent_oracle import oracle_validate_classic_ini, oracle_validate_sunpm_csv

REPO_ROOT = Path(__file__).resolve().parents[1]


def test_global_expansion_anchor_registers_and_source_hashes() -> None:
    assert len(GLOBAL_EXPANSION_SPECS) == 31
    by_key = {f"{s.vendor}/{s.range_name}": s for s in GLOBAL_EXPANSION_SPECS}

    for spec in GLOBAL_EXPANSION_SPECS:
        src = REPO_ROOT / spec.source_rel
        assert src.is_file(), f"Missing archived source {spec.source_rel}"
        raw = src.read_bytes()
        assert len(raw) == spec.source_bytes
        assert hashlib.sha256(raw).hexdigest() == spec.source_sha256

    # Apogee Instruments: 0-based FC03 F32
    sp522 = {(p.fc, p.address): p for p in by_key["ApogeeInstruments/SP_522"].points}
    assert sp522[(3, 0)].dtype == "F32"
    assert sp522[(3, 0)].tag == "IRRADIANCE"

    # Campbell Scientific: FC04 (CS241DM) & FC03 (MetSENS)
    cs241 = {(p.fc, p.address): p for p in by_key["CampbellScientific/CS241DM"].points}
    assert cs241[(4, 0)].dtype == "F32"
    ms550 = {(p.fc, p.address): p for p in by_key["CampbellScientific/MetSENS550_600"].points}
    assert ms550[(3, 0)].tag == "WIND_DIR"
    assert ms550[(3, 26)].dtype == "U32"

    # Comet: 0-based wire offset 48 (0x30) I16 0.1
    comet = {(p.fc, p.address): p for p in by_key["Comet/Tx5xx"].points}
    assert comet[(3, 48)].dtype == "I16"
    assert comet[(3, 48)].coef_a == "0.1"

    # Elsner Elektronik: 0-based FC04 Input Registers 0..16
    elsner = {(p.fc, p.address): p for p in by_key["Elsner/P03_3_Modbus_GPS"].points}
    assert len(elsner) == 16
    assert elsner[(4, 0)].dtype == "I16"
    assert elsner[(4, 16)].coef_a == "0.01"

    # Measurlogic: 0-based 11000+ I32_W
    dts = {(p.fc, p.address): p for p in by_key["Measurlogic/DTS_AC_Series"].points}
    assert dts[(3, 11000)].dtype == "I32_W"
    assert dts[(3, 14026)].tag == "E_EXP"

    # Morningstar: 0-based PDU FC03 U16 8..39
    ms = {(p.fc, p.address): p for p in by_key["Morningstar/SunSaver_MPPT"].points}
    assert ms[(3, 8)].tag == "U_DC"
    assert ms[(3, 39)].tag == "P_DC"

    # Rayleigh Instruments: 0-based FC03 F32_W 0..122
    ri = {(p.fc, p.address): p for p in by_key["RayleighInstruments/RI_F400_C"].points}
    assert len(ri) == 29
    assert ri[(3, 0)].dtype == "F32_W"
    assert ri[(3, 122)].dtype == "F32_W"

    # Veris Industries: FC03 F32 starting at 257 (0x101)
    veris = {(p.fc, p.address): p for p in by_key["Veris/E50B1_C2_C3"].points}
    assert veris[(3, 257)].dtype == "F32"
    assert veris[(3, 257)].tag == "E_TOT"

    # WattNode: 0-based FC03 F32 starting at 1000
    wn = {(p.fc, p.address): p for p in by_key["WattNode/WND_WR_MB"].points}
    assert len(wn) == 21
    assert wn[(3, 1000)].dtype == "F32"
    assert wn[(3, 1000)].tag == "E_TOT"

    # E+E Elektronik: word-swapped F32_W
    ee071 = {(p.fc, p.address): p for p in by_key["EE_Elektronik/EE071"].points}
    assert ee071[(4, 25)].dtype == "F32_W"
    ee872 = {(p.fc, p.address): p for p in by_key["EE_Elektronik/EE872"].points}
    assert ee872[(3, 1200)].dtype == "F32_W"

    # Accuenergy Acuvim II V3: 0-based FC03 F32/U32
    acuvim = {(p.fc, p.address): p for p in by_key["Accuenergy/Acuvim_II_V3"].points}
    assert acuvim[(3, 16384)].tag == "FREQ"
    assert acuvim[(3, 16418)].coef_a == "0.001"
    assert acuvim[(3, 16456)].dtype == "U32"

    # Chauvin Arnoux ULYS MD100-M: 0-based hex PDU FC03 F32
    ulys = {(p.fc, p.address): p for p in by_key["ChauvinArnoux/ULYS_MD100_M"].points}
    assert ulys[(3, 0x5000)].tag == "U_AC"
    assert ulys[(3, 0x6000)].tag == "E_TOT"

    # Finder 7E.78 / 7E.86: 0-based IEEE F32
    finder = {(p.fc, p.address): p for p in by_key["Finder/7E_78_86"].points}
    assert finder[(3, 0x1000)].tag == "U_AC_1"
    assert finder[(3, 0x1106)].tag == "E_IMP"

    # Morningstar TriStar MPPT: 0-based PDU FC03 fixed-scale
    tristar = {(p.fc, p.address): p for p in by_key["Morningstar/TriStar_MPPT"].points}
    assert tristar[(3, 35)].tag == "TEMP_INT"
    assert tristar[(3, 57)].tag == "E_TOT"


def test_global_expansion_double_pass_determinism_and_oracles(tmp_path: Path) -> None:
    d1 = tmp_path / "pass1"
    d2 = tmp_path / "pass2"
    res1 = GlobalExpansionEngine(REPO_ROOT).generate_all(output_root=d1)
    res2 = GlobalExpansionEngine(REPO_ROOT).generate_all(output_root=d2)
    assert len(res1) == 31
    assert set(res1) == set(res2)

    gen = Generator()
    for key in sorted(res1):
        csv1 = res1[key]
        csv2 = res2[key]
        assert csv1.read_bytes() == csv2.read_bytes(), f"Non-deterministic CSV for {key}"
        assert gen.validate_csv_detailed(str(csv1), strict=True).is_valid
        ok, issues = verify_file_pillars(csv1, strict_crlf=True)
        assert ok, f"5-Pillar violation for {key}: {issues}"
        assert not oracle_validate_sunpm_csv(csv1)

        ini1 = csv1.parent.parent / "WebdynSun" / csv1.with_suffix(".ini").name
        ini2 = csv2.parent.parent / "WebdynSun" / csv2.with_suffix(".ini").name
        assert ini1.is_file() and ini2.is_file()
        assert ini1.read_bytes() == ini2.read_bytes(), f"Non-deterministic INI for {key}"
        ini_ok, ini_issues = verify_webdynsun_ini(ini1)
        assert ini_ok, f"INI verification failed for {key}: {ini_issues}"
        assert not oracle_validate_classic_ini(ini1)


def test_global_expansion_virtual_modbus_roundtrip(tmp_path: Path) -> None:
    prod = REPO_ROOT / "production"
    targets = [
        prod / "Elsner" / "P03_3_Modbus" / "WebdynSunPM" / "SEN_Elsner_P03_3_Modbus_Generic.csv",
        prod
        / "Morningstar"
        / "SunSaver_MPPT"
        / "WebdynSunPM"
        / "OTH_Morningstar_SunSaver_MPPT_Generic.csv",
        prod
        / "RayleighInstruments"
        / "RI_F400_C"
        / "WebdynSunPM"
        / "MET_RayleighInstruments_RI_F400_C_Generic.csv",
        prod / "WattNode" / "WND_WR_MB" / "WebdynSunPM" / "MET_WattNode_WND_WR_MB_Generic.csv",
        prod / "EE_Elektronik" / "EE872" / "WebdynSunPM" / "SEN_EE_Elektronik_EE872_Generic.csv",
        prod
        / "Measurlogic"
        / "DTS_AC_Series"
        / "WebdynSunPM"
        / "MET_Measurlogic_DTS_AC_Series_Generic.csv",
    ]
    for csv_path in targets:
        assert csv_path.is_file(), f"Missing materialized CSV: {csv_path}"
        ini_path = tmp_path / f"{csv_path.stem}.ini"
        ok, skipped = convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path)
        assert ok and not skipped

        banks: dict[int, dict[int, int]] = {3: {}, 4: {}}
        with csv_path.open("r", encoding="utf-8", newline="") as fh:
            for row in list(csv.reader(fh, delimiter=";"))[1:]:
                fc = int(row[1])
                base = int(row[2].split("_", 1)[0])
                words = max(Generator.get_register_count(row[3], row[2]), 1)
                for off in range(words):
                    banks[fc][base + off] = 0x3F80 if off == 0 else 1

        unit = EquipmentUnit(unit_id=1, name=csv_path.stem, banks=banks)
        with VirtualModbusServer({1: unit}) as srv:
            csv_vals = poll_sunpm_csv(
                csv_path, srv.host, srv.port, unit_id=1, skip_non_numeric=True
            )
            ini_vals = poll_webdynsun_ini(
                ini_path, srv.host, srv.port, unit_id=1, skip_non_numeric=True
            )
        assert csv_vals and ini_vals, f"VirtualModbusServer decoded nothing for {csv_path.name}"
