from pathlib import Path

from DefFileGenerator.foxess_definitions_engine import (
    CANONICAL_FOXESS_RANGES,
    validate_foxess_catalog,
)


ROOT = Path(__file__).resolve().parents[2]


def test_production_foxess_has_all_canonical_ranges() -> None:
    assert len(CANONICAL_FOXESS_RANGES) == 9
    assert validate_foxess_catalog(ROOT / "production") == []


def test_validator_reports_missing_companion_without_mutating(tmp_path: Path) -> None:
    fox_root = tmp_path / "production" / "FoxESS"
    for range_name in CANONICAL_FOXESS_RANGES:
        (fox_root / range_name / "WebdynSunPM").mkdir(parents=True)
        (fox_root / range_name / "WebdynSun").mkdir()
        (fox_root / range_name / "WebdynSunPM" / f"{range_name}.csv").write_text("", encoding="utf-8")
        (fox_root / range_name / "WebdynSun" / f"{range_name}.ini").write_text("", encoding="utf-8")
    (fox_root / "H3" / "WebdynSun" / "H3.ini").unlink()

    errors = validate_foxess_catalog(tmp_path / "production")

    assert any("H3: expected one WebdynSun INI" in error for error in errors)
    assert (fox_root / "H3" / "WebdynSunPM" / "H3.csv").exists()
