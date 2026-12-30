"""Regression cases for independent Classic reconciliation."""

from scripts.audit_rebuild import reconcile

CSV = """Modbus;Sensor;Test;Device;;;;;;;
1;3;25;F32;CDAB;Temperature;TEMP_AMB;1;0;degC;0
2;3;27;U16;;Count;;0.01;0;;0
"""
INI = """Modbus_RequestsTables={
1;Req1;3;0;25;3;1;2;;
}
Modbus_VariablesTables={
1;1;Temperature;8;1;1;;;1;0;degC;0
2;1;Count;3;2;3;;;0.01;0;;0
}
"""


def test_independent_reconciliation() -> None:
    assert reconcile(CSV, INI) == (0, 0)
    for wrong in (
        INI.replace("8;1;1", "7;1;1"),
        INI.replace("3;2;3", "3;1;3"),
        INI.replace("3;2;3", "3;2;2"),
        INI.replace("0.01", "0.1"),
    ):
        assert reconcile(CSV, wrong) == (1, 1)


def test_reconcile_classic_labels_and_units_without_masking_drift() -> None:
    source = CSV.replace("Temperature", "[Sensor] Alarm}").replace("degC", "[degC]")
    target = INI.replace("Temperature", "Sensor] Alarm)").replace("degC", "degC]")
    assert reconcile(source, target) == (0, 0)
    for wrong in (
        target.replace("Alarm)", "Alarm}"),
        target.replace("degC]", "degC"),
        target.replace("Sensor]", "[Sensor]"),
        target.replace("0.01", "0.1"),
    ):
        assert reconcile(source, wrong) == (1, 1)


def test_explicit_cdab_roundtrip(tmp_path):
    import pytest

    from DefFileGenerator.virtual_lab.modbus_sim import (
        EquipmentUnit,
        VirtualModbusServer,
        poll_sunpm_csv,
        poll_webdynsun_ini,
    )
    from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

    source = tmp_path / "sample.csv"
    target = tmp_path / "sample.ini"
    source.write_bytes(CSV.replace(";0\n", ";4\n").replace("\n", "\r\n").encode())
    assert convert_sunpm_csv_to_webdynsun_ini(source, target) == (True, [])
    unit = EquipmentUnit(unit_id=1, name="EE210", banks={3: {25: 0x2900, 26: 0x41C2, 27: 123}})
    with VirtualModbusServer({1: unit}) as srv:
        expected = pytest.approx({"Temperature": 24.270019, "Count": 1.23})
        assert poll_sunpm_csv(source, srv.host, srv.port, unit_id=1) == expected
        assert poll_webdynsun_ini(target, srv.host, srv.port, unit_id=1) == expected


def test_lc300_uses_modbus_master_table(tmp_path):
    import csv

    from scripts.build_candidates import build_lc300

    build_lc300(tmp_path)
    source = next(tmp_path.glob("*.csv"))
    rows = list(csv.reader(source.read_text(encoding="utf-8").splitlines(), delimiter=";"))[1:]
    assert len(rows) == 29
    assert rows[0][1:4] == ["4", "9999", "U16"]
    charge = next(row for row in rows if row[5] == "System available charge energy")
    assert charge[1:4] == ["4", "10021", "U32_W"]
    assert float(charge[7]) == 0.1
    assert all(9999 <= int(row[2]) <= 10045 for row in rows)
    assert reconcile(
        source.read_text(encoding="utf-8"), source.with_suffix(".ini").read_text(encoding="utf-8")
    ) == (0, 0)


def test_trial_profiles_on_virtual_wire(tmp_path):
    import csv

    from DefFileGenerator.virtual_lab.modbus_sim import (
        EquipmentUnit,
        VirtualModbusServer,
        poll_sunpm_csv,
        poll_webdynsun_ini,
    )
    from scripts import build_candidates

    build_candidates.main(tmp_path)
    profiles = list(tmp_path.glob("*.csv"))
    assert len(profiles) == 14
    vectors = {
        "F32_W": [0x2900, 0x41C2],
        "F32": [0x41C2, 0x2900],
        "I16": [123],
        "U16": [123],
        "U32_W": [123, 0],
        "I32_W": [123, 0],
    }
    with VirtualModbusServer({}) as server:
        for path in profiles:
            banks = {3: {}, 4: {}}
            expected = {}
            rows = list(csv.reader(path.read_text(encoding="utf-8").splitlines(), delimiter=";"))[
                1:
            ]
            for row in rows:
                assert row[10] == "4"
                words = vectors[row[3]]
                value = 24.27001953125 if row[3].startswith("F") else 123
                expected[row[5]] = value * float(row[7])
                banks[int(row[1])].update(enumerate(words, int(row[2])))
            assert len(expected) == len(rows)
            server.set_unit(EquipmentUnit(unit_id=1, name=path.stem, banks=banks))
            assert poll_sunpm_csv(path, server.host, server.port, unit_id=1) == expected
            assert (
                poll_webdynsun_ini(path.with_suffix(".ini"), server.host, server.port, unit_id=1)
                == expected
            )


def test_protocol_and_model_identity_precede_label_matching():
    from scripts.import_and_organize_sources import match_definitions

    files = {"sunspec": ["INV_Inverter_103_Generic.csv", "INV_Inverter_1103_Generic.csv"]}
    assert match_definitions("SunSpec", "", "SunSpec_Model_103_Inverter.json", files) == [
        "INV_Inverter_103_Generic.csv"
    ]
    assert not match_definitions("SunSpec", "", "SunSpec_Model_64101_Inverter.json", files)
    assert not match_definitions("SunSpec", "", "IEC104_Inverter.xlsx", files)
