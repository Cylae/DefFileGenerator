"""MCT family regressions using the French tables linked in docs/lettel.md."""

import csv
import struct
from pathlib import Path

import pytest

from scripts import generate_lettel_mct as mct


def test_mct_protocol_examples_and_option_boundaries() -> None:
    maps = {name: {int(row["Info2"]): row for row in rows} for name, rows in mct.profiles().items()}
    assert {name: len(rows) for name, rows in maps.items()} == {
        "MCT1-140": 81,
        "MCT1-140T": 146,
        "MCT1-1100": 84,
        "MCT1-1100T": 149,
        "MCT2": 45,
        "MCT2-T": 65,
        "MCT4": 88,
        "MCT4-T": 108,
        "MCT4_PhaseEnergy": 100,
        "MCT4-T_PhaseEnergy": 120,
    }
    for model, fields in maps.items():
        voltage = fields[0]
        assert voltage["Info3"] == "F32" and voltage["Unit"] == "V"
        value = struct.unpack(">f", bytes.fromhex("43 68 99 9A"))[0]
        assert value * float(voltage["CoefA"]) == pytest.approx(232.6)
        assert all(r["Info1"] == "3" and r["Action"] == "4" for r in fields.values())
        assert not any(a >= 0x800 or 0x5FA <= a <= 0x5FF for a in fields)
        assert (0x118 in fields) == model.split("_")[0].endswith("T")
        if 0x118 in fields:
            last = 0x198 if model.startswith("MCT1") else 0x13E
            assert set(range(0x118, last + 1, 2)) == {a for a in fields if 0x118 <= a < 0x200}
        assert (0x3C in fields) == model.endswith("_PhaseEnergy")
        assert fields[0x106]["CoefA"] == "10" and fields[0x106]["Unit"] == "Wh"
    assert maps["MCT1-140"][0x200]["CoefA"] == "0.1"
    assert maps["MCT1-140"][0x201]["CoefA"] == "0.01"
    assert maps["MCT1-140"][0x202]["CoefA"] == "10"
    assert maps["MCT1-140"][0x205]["CoefA"] == "0.001"
    assert maps["MCT1-140"][0xE]["Unit"] == "Wh"
    assert maps["MCT2"][0xE]["Unit"] == "kWh"
    assert not {0x10C, 0x601, 0x606, 0x607, 0x612} & maps["MCT1-140"].keys()
    assert 0x200 not in maps["MCT1-1100"]
    assert 0x204 not in maps["MCT2"]
    assert maps["MCT4"][0x34]["Tag"] == "E_IMP"
    assert "secondary" in maps["MCT4"][0x106]["Name"]
    assert not maps["MCT4"].keys() & set(range(0x215, 0x219))
    assert maps["MCT4"][0x219]["Unit"] == "Hz"


def test_read_only_classic_equivalence(tmp_path: Path) -> None:
    root = mct._publish(tmp_path)
    with pytest.raises(FileExistsError):
        mct._publish(tmp_path)
    for model, measurements in mct.profiles().items():
        profile = next((root / model / "WebdynSunPM").glob("*.csv"))
        with profile.open(encoding="utf-8", newline="") as stream:
            header, *rows = csv.reader(stream, delimiter=";")
        assert header[:4] == ["Modbus", "Meter", "Lettel", model + " Generic"]
        assert len(rows) == len(measurements)
        ini = next((root / model / "WebdynSun").glob("*.ini"))
        requests = {}
        variables = []
        for line in ini.read_text(encoding="utf-8").splitlines():
            if not line[:1].isdigit():
                continue
            fields = line.split(";")
            if len(fields) == 10:
                assert fields[2:4] == ["3", "0"] and 1 <= int(fields[5]) <= 100
                requests[fields[0]] = int(fields[4])
            else:
                variables.append(fields)
        for actual, expected, raw in zip(variables, measurements, rows, strict=True):
            address = requests[actual[1]] + int(actual[5]) - 1
            assert address == int(expected["Info2"]) == int(raw[2])
            assert actual[3:5] == [{"F32": "7", "I16": "3", "I32": "5"}[expected["Info3"]], "1"]
            assert (
                actual[8:] == raw[7:] == [expected[k] for k in ("CoefA", "CoefB", "Unit", "Action")]
            )


def test_mct_rejects_modified_pdf(tmp_path: Path) -> None:
    (tmp_path / "mct1-140_table_modbus_fr.pdf").write_bytes(b"unknown revision")
    with pytest.raises(ValueError, match="Unreviewed table"):
        mct.generate(tmp_path, tmp_path / "output")
    assert not (tmp_path / "output").exists()


def test_mct_conversion_failure_does_not_publish_partial_folder(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(mct, "convert_sunpm_csv_to_webdynsun_ini", lambda *_: (False, ["failed"]))
    with pytest.raises(ValueError, match="Invalid Classic"):
        mct._publish(tmp_path)
    assert list(tmp_path.iterdir()) == []
