"""Assertions shared by the released catalog mirror suites."""

from pathlib import Path

from DefFileGenerator.io_utils import find_definition_file


def assert_released_pair_mirrors(root: Path, filename: str) -> None:
    production = find_definition_file(root / "production", filename)
    production_ini = production.parent.parent / "WebdynSun" / production.with_suffix(".ini").name
    csv_bytes = production.read_bytes()
    ini_bytes = production_ini.read_bytes()
    for catalog in ("Definitions", "generated_definitions", "tagged_definitions"):
        target = find_definition_file(root / catalog, filename)
        assert target.is_file(), f"Missing mirror in {catalog}: {filename}"
        assert target.read_bytes() == csv_bytes, f"CSV mirror differs in {catalog}: {filename}"
        target_ini = target.parent.parent / "WebdynSun" / target.with_suffix(".ini").name
        assert target_ini.is_file(), f"Missing INI mirror in {catalog}: {filename}"
        assert target_ini.read_bytes() == ini_bytes, f"INI mirror differs in {catalog}: {filename}"
