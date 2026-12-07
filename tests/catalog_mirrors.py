"""Assertions shared by the released catalog validation suites."""

from pathlib import Path

from DefFileGenerator.io_utils import find_definition_file


def assert_released_pair_mirrors(root: Path, filename: str) -> None:
    production = find_definition_file(root / "production", filename)
    assert production.is_file(), f"Missing production definition: {filename}"
    production_ini = production.parent.parent / "WebdynSun" / production.with_suffix(".ini").name
    assert production_ini.is_file(), f"Missing companion INI in production: {production_ini.name}"
