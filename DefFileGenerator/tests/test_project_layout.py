from pathlib import Path

from DefFileGenerator.project_layout import ProjectLayout


def test_production_range_paths_are_canonical(tmp_path: Path) -> None:
    layout = ProjectLayout(tmp_path)
    expected = tmp_path / "production" / "SolarEdge" / "SE_Series" / "WebdynSunPM"
    assert layout.production_range("SolarEdge", "SE_Series") == expected
    assert (
        layout.production_definition("FoxESS", "P3_H3_Pro", "INV_FoxESS_P3_H3_Pro_Generic.csv")
        == tmp_path
        / "production"
        / "FoxESS"
        / "P3_H3_Pro"
        / "WebdynSunPM"
        / "INV_FoxESS_P3_H3_Pro_Generic.csv"
    )
