"""Independent FC03, scale and Classic layout checks against Lettel MAP4-3415 pp. 2, 7–17."""

import csv
import json
from pathlib import Path

import pytest

from scripts.generate_lettel import STEM, generate


def test_map4_3415_complete_pair(tmp_path: Path) -> None:
    result = generate(tmp_path)
    assert json.loads((result / "VERSIONS.json").read_bytes())["manufacturer"] == "Lettel"
    profile = result / "WebdynSunPM" / f"{STEM}.csv"
    original = profile.read_bytes()
    with pytest.raises(FileExistsError):
        generate(tmp_path)
    assert profile.read_bytes() == original
    with profile.open(encoding="utf-8", newline="") as stream:
        header, *rows = csv.reader(stream, delimiter=";")
    assert header[:4] == ["Modbus", "Meter", "Lettel", "MAP4-3415 Generic"]
    assert all(len(r) == 11 and r[1] == "3" and r[10] == "4" for r in rows)
    assert len({r[5].casefold() for r in rows}) == len(rows)
    by_address = {int(r[2]): r for r in rows}
    assert len(by_address) == len(rows) == 445
    assert [a for a, r in by_address.items() if r[3] == "F32"] == list(range(6, 82, 2))
    assert by_address[6][5:10] == ["Ua", "U_AC_1", "1", "0", "V"]
    assert by_address[0x10C][7:10] == ["0.001", "0", "A"]
    assert by_address[0x120][7:10] == ["0.01", "0", "Hz"]
    assert by_address[0x128][3] == "I32"
    assert by_address[0x412][7:10] == ["0.01", "0", "%"]
    assert by_address[0x612][5:10] == ["Énergie active importée J-30 creuse", "", "1", "0", "Wh"]
    assert set(by_address).isdisjoint({0x123, 0x140, 0x1CD, 0x309, 0x400, 0x4D6, 0x800})
    ini = result / "WebdynSun" / f"{STEM}.ini"
    requests = {}
    decoded = []
    for line in ini.read_text(encoding="utf-8").splitlines():
        if not line[:1].isdigit():
            continue
        fields = line.split(";")
        if len(fields) == 10:
            assert fields[2:4] == ["3", "0"] and 1 <= int(fields[5]) <= 100
            requests[fields[0]] = int(fields[4])
        else:
            address = requests[fields[1]] + int(fields[5]) - 1
            row = by_address[address]
            assert fields[3:5] == [{"F32": "7", "I16": "3", "I32": "5"}[row[3]], "1"]
            assert fields[8:] == row[7:]
            decoded.append(address)
    assert decoded == list(by_address)


def test_unknown_table_rejected_before_publication(tmp_path: Path) -> None:
    source = tmp_path / "revised.pdf"
    source.write_bytes(b"revised")
    with pytest.raises(ValueError, match="Unreviewed"):
        generate(tmp_path, source)
    assert not (tmp_path / "Lettel/MAP4-3415").exists()
