from pathlib import Path

import pytest

from DefFileGenerator.project_layout import ProjectLayout, find_manufacturer_range
from DefFileGenerator.range_consolidator import canonical_manufacturer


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


def test_production_paths_find_categorized_ranges_and_reject_duplicates(tmp_path: Path) -> None:
    layout = ProjectLayout(tmp_path)
    manufacturer_root = layout.production / "Vendor"
    expected = manufacturer_root / "Meter" / "Model_A" / "WebdynSunPM"
    assert layout.production_range("Vendor", "Model_A", category="Meter") == expected

    expected.mkdir(parents=True)
    assert layout.production_definition("Vendor", "Model_A", "MET_Vendor_Model_A.csv") == (
        expected / "MET_Vendor_Model_A.csv"
    )
    assert find_manufacturer_range(manufacturer_root, "Other_Model") is None

    (manufacturer_root / "Model_A" / "WebdynSunPM").mkdir(parents=True)
    with pytest.raises(ValueError, match="Ambiguous equipment range"):
        layout.production_range("Vendor", "Model_A")
