from pathlib import Path

import pytest

from DefFileGenerator.project_layout import ProjectLayout
from DefFileGenerator.range_consolidator import canonical_manufacturer
from DefFileGenerator.vendors import dyness, mars


@pytest.mark.parametrize("vendor", [dyness, mars])
def test_vendor_cli_resolves_default_paths_before_parsing(vendor, capsys) -> None:
    with pytest.raises(SystemExit) as result:
        vendor.main(["--help"])
    assert result.value.code == 0
    assert "--out-dir" in capsys.readouterr().out


@pytest.mark.parametrize(
    ("label", "manufacturer"),
    [
        ("SOLAX-X1-X3-GENERIC", "SolaX"),
        ("A-eberle", "AEberle"),
        ("Ecs-Optec", "EcsOptec"),
        ("Meier-nt", "MeierNT"),
        ("MarsEnergy", "MarsRenewable"),
        ("Mars-Renewable", "MarsRenewable"),
    ],
)
def test_staging_alias_resolves_to_manufacturer(label: str, manufacturer: str) -> None:
    assert canonical_manufacturer(label) == manufacturer
    assert canonical_manufacturer("", csv_header_mfg=label) == manufacturer
    root = Path(__file__).resolve().parents[1]
    assert (root / "production" / manufacturer).is_dir()
    assert not (root / "production" / label).exists()


def test_production_range_paths_are_canonical(tmp_path: Path) -> None:
    layout = ProjectLayout(tmp_path)
    expected = tmp_path / "production" / "SolarEdge" / "SE_Series" / "WebdynSunPM"
    assert layout.production_range("SolarEdge", "SE_Series") == expected
    assert layout.catalog_roots == (layout.production,)
    assert layout.examples == tmp_path / "examples"
    assert (
        layout.production_definition("FoxESS", "P3_H3_Pro", "INV_FoxESS_P3_H3_Pro_Generic.csv")
        == tmp_path
        / "production"
        / "FoxESS"
        / "P3_H3_Pro"
        / "WebdynSunPM"
        / "INV_FoxESS_P3_H3_Pro_Generic.csv"
    )
