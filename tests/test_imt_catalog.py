"""Regression checks for the IMT January 2026 instruction sheet, pages 1 and 5."""

import hashlib
import json
from pathlib import Path

from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini


def test_imt_active_channels(tmp_path: Path) -> None:
    root = Path(__file__).resolve().parents[1] / "catalog" / "IMT"
    index = json.loads((root / "definitions.index.json").read_text(encoding="utf-8"))
    expected = {
        "T": [0, 7],
        "2T": [0, 7, 8],
        "2T-v": [0, 3, 7, 8],
        "T-Tm": [0, 7, 8],
        "3T": [0, 7, 8, 9],
    }
    assert index["firmware"] == "2.03"
    assert len(index["models"]) == len(expected)
    for number, (variant, channels) in enumerate(expected.items(), 1):
        item = index["models"][number - 1]
        assert item["prefix"] == f"485-{number}"
        assert item["model"] == f"Si-RS485TC-{variant}-MB"
        assert item["active"] == ", ".join(map(str, channels))
        paths = {}
        for name, digest in item["files"].items():
            path = root / name
            assert path.parent == root
            assert hashlib.sha256(path.read_bytes()).hexdigest() == digest
            paths[path.suffix] = path
        csv, ini = paths[".csv"], paths[".ini"]
        assert verify_file_pillars(csv, strict_crlf=True)[0]
        lines = csv.read_text(encoding="utf-8").splitlines()
        assert lines[0].split(";")[3] == item["model"].replace("-", "_")
        for line, address in zip(lines[1:], channels, strict=True):
            fields = line.split(";")
            assert fields[1:4] == ["4", str(address), "U16" if address in (0, 3) else "I16"]
            unit = {0: "W/m2", 3: "m/s"}.get(address, "°C")
            assert fields[7:] == ["0.100000", "0.000000", unit, "4"]
        assert verify_webdynsun_ini(ini)[0]
        rebuilt = tmp_path / csv.with_suffix(".ini").name
        assert convert_sunpm_csv_to_webdynsun_ini(csv, rebuilt)[0]
        assert rebuilt.read_bytes() == ini.read_bytes()
