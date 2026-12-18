"""Check the supplementary catalog separately from the protected production tree."""

import hashlib
import json
from pathlib import Path

import pytest

from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini
from tests.test_independent_oracle import oracle_validate_classic_ini, oracle_validate_sunpm_csv

ROOT = Path(__file__).resolve().parents[1] / "catalog"


@pytest.mark.parametrize(("vendor", "count"), [("Gill", 19), ("IMT", 5)])
def test_supplementary_catalog(vendor: str, count: int, tmp_path: Path) -> None:
    root = ROOT / vendor
    index = json.loads((root / "index.json").read_text(encoding="utf-8"))
    models = index["models"]
    assert len(models) == len({item["model"] for item in models}) == count
    referenced = set()
    for item in models:
        paths = {}
        for name, digest in item["files"].items():
            assert Path(name).name == name
            path = root / name
            assert hashlib.sha256(path.read_bytes()).hexdigest() == digest
            referenced.add(path)
            paths[path.suffix] = path
        csv, ini = paths[".csv"], paths[".ini"]
        assert not oracle_validate_sunpm_csv(csv)
        assert not oracle_validate_classic_ini(ini)
        assert verify_file_pillars(csv, strict_crlf=True)[0]
        assert verify_webdynsun_ini(ini)[0]
        rebuilt = tmp_path / csv.with_suffix(".ini").name
        assert convert_sunpm_csv_to_webdynsun_ini(csv, rebuilt)[0]
        assert rebuilt.read_bytes() == ini.read_bytes()
        if vendor == "Gill":
            check_gill(csv, ini, item["model"], item["firmware"])
    assert referenced == set(root.glob("*.csv")) | set(root.glob("*.ini"))


def check_gill(csv: Path, ini: Path, model: str, firmware: str) -> None:
    lines = csv.read_text(encoding="utf-8").splitlines()
    assert lines[0].split(";")[3] == "MaxiMet_" + model.replace(" ", "_")
    assert firmware == ("2.29.08" if model.startswith("GMX552") else "2.26.04")
    channels = [line.split(";") for line in lines[1:]]
    gps = {row[5].lower(): row[9] for row in channels if row[5].startswith("GPS ")}
    assert gps == (
        {"gps longitude": "°", "gps latitude": "°", "gps height": "m"}
        if model.endswith(" GPS")
        else {}
    )
    words = []
    for row in channels:
        assert row[1] == "3" and row[10] == "4"
        address, _, length = row[2].partition("_")
        width = int(length) // 2 if row[3] == "STRING" else 2
        words.extend(range(int(address), int(address) + width))
    assert words == list(range(len(words)))
    requests = ini.read_text(encoding="utf-8").split("}", 1)[0].splitlines()[2:]
    actual = []
    for request in requests:
        fields = request.split(";")
        assert fields[2:4] == ["3", "0"] and fields[6:8] == ["1", "2"]
        start, size = map(int, fields[4:6])
        assert 1 <= size <= 32
        actual.extend(range(start, start + size))
    assert actual == words
