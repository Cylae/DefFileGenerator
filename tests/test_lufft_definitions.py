"""Cross-check the Lufft V37 model matrix and FC04 addresses in both formats."""

from __future__ import annotations

import csv
import hashlib
import json
from pathlib import Path

import pytest

from DefFileGenerator.catalog_service import verify_catalog
from DefFileGenerator.vendors.lufft import generate_lufft_definitions

SOURCE = (
    Path(__file__).resolve().parents[1]
    / "sources/Lufft/Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf"
)


def test_lufft_model_coverage_and_classic_requests(tmp_path: Path) -> None:
    # V37 pp. 7–10, 128–134. The various WS30x pyranometers share one register layout.
    weather = {2, 3, 4, *range(10, 18), *range(31, 39), *range(71, 83), 98, 100, 101}
    wind = {5, *range(18, 23), 26, 40, *range(42, 48), 109}
    gauge = {5, 25, 48, 50}
    radar = gauge | {41}
    radiation = {6, *range(27, 31)}
    expected = {
        100: radar | {102, *range(149, 153)},
        200: wind,
        300: weather,
        301: weather | radiation,
        400: weather | radar,
        401: weather | gauge,
        500: weather | wind | {39},
        501: weather | wind | radiation | {39, 83},
        600: weather | wind | radar | {39, 86, 89, 90, 91},
        601: weather | wind | gauge | {39},
        700: weather | wind | radar | radiation | {39},
        800: weather | wind | radar | radiation | {39, 7, 110, 111},
    }
    paths = generate_lufft_definitions(SOURCE, tmp_path / "first")
    repeat = generate_lufft_definitions(SOURCE, tmp_path / "second")
    assert set(paths) == {f"WS{number}_UMB" if number != 600 else "WS600" for number in expected}
    assert verify_catalog(tmp_path / "first").passed
    expected_hash = hashlib.sha256(SOURCE.read_bytes()).hexdigest()
    for number, addresses in expected.items():
        key = f"WS{number}_UMB" if number != 600 else "WS600"
        path = paths[key]
        ini = path.parents[1] / "WebdynSun" / f"{path.stem}.ini"
        assert path.read_bytes() == repeat[key].read_bytes()
        assert ini.read_bytes() == (repeat[key].parents[1] / "WebdynSun" / ini.name).read_bytes()
        versions = json.loads((path.parents[1] / "VERSIONS.json").read_bytes())
        assert versions["sources"][0]["sha256"] == expected_hash
        assert all(item["sources"] == [SOURCE.name] for item in versions["files"].values())
        header, *rows = csv.reader(path.read_text(encoding="utf-8").splitlines(), delimiter=";")
        if number == 600:
            assert path.name == "MET_Lufft_WS600_Generic.csv"
            assert header[:4] == ["Modbus", "Meter", "Lufft", "WS600 Generic"]
            by_address = {int(row[2]): row for row in rows}
            assert by_address[100][5:7] == ["Specific enthalpy", ""]
            assert by_address[101][9] == "kg/m3"
            assert by_address[109][9] == "%"
            assert by_address[42][6] == "WIND_SPEED" and not by_address[26][6]
        else:
            assert header[:4] == ["Modbus", "Sensor", "Lufft", f"WS{number}-UMB"]
        if number == 501:
            assert path.name == "SEN_Lufft_WS501_UMB_Generic.csv"
            assert {"GHI", "TEMP_AMB"} <= {row[6] for row in rows}
        assert [int(r[2]) for r in rows] == sorted(addresses | {0, 1})
        for row in rows:
            address = int(row[2])
            assert row[1] == row[10] == "4"
            unsigned = address <= 7 or address in {26, 48, 50, 102, 109, 110, 111}
            assert row[3] == ("U16" if unsigned else "I16")
            factor = {48: 0.01, 50: 0.01, 101: 0.001, 102: 0.0001}.get(
                address, 1 if unsigned or address == 25 else 0.1
            )
            assert float(row[7]) == factor and float(row[8]) == 0
        requests = ini.read_text(encoding="utf-8").split("Modbus_RequestsTables={")[1].split("}")[0]
        polled = []
        for line in requests.strip().splitlines():
            if line.startswith("#"):
                continue
            fields = line.split(";")
            assert fields[2:4] == ["4", "0"] and fields[6:8] == ["1", "2"]
            start, count = map(int, fields[4:6])
            polled.extend(range(start, start + count))
        assert polled == sorted(addresses | {0, 1})  # no reads across destructive gaps


def test_lufft_rejects_revised_manual_or_existing_output(tmp_path: Path) -> None:
    modified = tmp_path / SOURCE.name
    modified.write_bytes(b"X" * SOURCE.stat().st_size)
    with pytest.raises(ValueError, match="manual"):
        generate_lufft_definitions(modified, tmp_path / "output")
    assert not (tmp_path / "output").exists()
    existing = tmp_path / "Lufft"
    existing.mkdir()
    with pytest.raises(FileExistsError):
        generate_lufft_definitions(SOURCE, tmp_path)
    assert not list(existing.iterdir())


def test_lufft_aborts_incomplete_batch(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from DefFileGenerator.vendors import lufft

    def incomplete(csv_path: Path, ini_path: Path) -> tuple[bool, list[str]]:
        return True, ["measurement omitted"]

    monkeypatch.setattr(lufft, "convert_sunpm_csv_to_webdynsun_ini", incomplete)
    with pytest.raises(ValueError, match="Incomplete"):
        generate_lufft_definitions(SOURCE, tmp_path)
    assert not list(tmp_path.iterdir())
