from pathlib import Path

from DefFileGenerator.vendors.foxess import (
    CANONICAL_FOXESS_RANGES,
    validate_foxess_catalog,
)

ROOT = Path(__file__).resolve().parents[1]


def test_production_foxess_has_all_canonical_ranges() -> None:
    assert len(CANONICAL_FOXESS_RANGES) == 10
    assert validate_foxess_catalog(ROOT / "production") == []


def test_validator_reports_missing_companion_without_mutating(tmp_path: Path) -> None:
    fox_root = tmp_path / "production" / "FoxESS"
    for range_name in CANONICAL_FOXESS_RANGES:
        (fox_root / range_name / "WebdynSunPM").mkdir(parents=True)
        (fox_root / range_name / "WebdynSun").mkdir()
        (fox_root / range_name / "WebdynSunPM" / f"{range_name}.csv").write_text(
            "", encoding="utf-8"
        )
        (fox_root / range_name / "WebdynSun" / f"{range_name}.ini").write_text("", encoding="utf-8")
    (fox_root / "H3" / "WebdynSun" / "H3.ini").unlink()

    errors = validate_foxess_catalog(tmp_path / "production")

    assert any("H3: expected one WebdynSun INI" in error for error in errors)
    assert (fox_root / "H3" / "WebdynSunPM" / "H3.csv").exists()


def test_validator_rejects_overlaps_and_non_finite_scale(tmp_path: Path) -> None:
    range_dir = tmp_path / "production" / "FoxESS" / "H3"
    csv_dir = range_dir / "WebdynSunPM"
    ini_dir = range_dir / "WebdynSun"
    csv_dir.mkdir(parents=True)
    ini_dir.mkdir()
    (csv_dir / "H3.csv").write_text(
        "Modbus;Inverter;FoxESS;H3;;;;;;;\n"
        "1;3;31000;U16;;State;STATE;1;0;;4\n"
        "2;3;31000;U16;;Duplicate;;NaN;0;;4\n",
        encoding="utf-8",
    )
    (ini_dir / "H3.ini").write_text("[definition]\n", encoding="utf-8")

    errors = validate_foxess_catalog(tmp_path / "production")

    assert any("H3: row 2 overlaps" in error for error in errors)
    assert any("H3: row 2 has invalid scale" in error for error in errors)


def test_validator_allows_word_plus_disjoint_bits_and_rejects_overlapping_bits(
    tmp_path: Path,
) -> None:
    range_dir = tmp_path / "production" / "FoxESS" / "H3"
    csv_dir = range_dir / "WebdynSunPM"
    ini_dir = range_dir / "WebdynSun"
    csv_dir.mkdir(parents=True)
    ini_dir.mkdir()
    (csv_dir / "H3.csv").write_text(
        "Modbus;Inverter;FoxESS;H3;;;;;;;\n"
        "1;3;39063_0_16;BITS;;Status Word;;1;0;;4\n"
        "2;3;39063_0_4;BITS;;Low Nibble;;1;0;;4\n"
        "3;3;39063_2_4;BITS;;Overlapping Slice;;1;0;;4\n",
        encoding="utf-8",
    )
    (ini_dir / "H3.ini").write_text("[definition]\n", encoding="utf-8")

    errors = validate_foxess_catalog(tmp_path / "production")

    assert not any("H3: row 2 overlaps" in error for error in errors)
    assert any("H3: row 3 overlaps" in error for error in errors)


def test_validator_allows_u16_parent_plus_disjoint_bits_and_rejects_dup_u16(
    tmp_path: Path,
) -> None:
    range_dir = tmp_path / "production" / "FoxESS" / "H3"
    csv_dir = range_dir / "WebdynSunPM"
    ini_dir = range_dir / "WebdynSun"
    csv_dir.mkdir(parents=True)
    ini_dir.mkdir()
    (csv_dir / "H3.csv").write_text(
        "Modbus;Inverter;FoxESS;H3;;;;;;;\n"
        "1;3;39063;U16;;Fault Word;;1;0;;4\n"
        "2;3;39063_0_1;BITS;;Fault Bit 0;;1;0;;9\n"
        "3;3;39063_1_1;BITS;;Fault Bit 1;;1;0;;9\n"
        "4;3;39063;U16;;Duplicate Word;;1;0;;4\n"
        "5;3;39063_0_2;BITS;;Overlapping Bit Slice;;1;0;;9\n",
        encoding="utf-8",
    )
    (ini_dir / "H3.ini").write_text("[definition]\n", encoding="utf-8")

    errors = validate_foxess_catalog(tmp_path / "production")

    assert not any("H3: row 2 overlaps" in error for error in errors)
    assert not any("H3: row 3 overlaps" in error for error in errors)
    assert any("H3: row 4 overlaps" in error for error in errors)
    assert any("H3: row 5 overlaps" in error for error in errors)


def test_validator_rejects_legacy_controls_quotes_reserves_and_cmd_action4(
    tmp_path: Path,
) -> None:
    prod = tmp_path / "production"
    fox_root = prod / "FoxESS"
    (fox_root / "Legacy_Old" / "WebdynSunPM").mkdir(parents=True)
    rng = fox_root / "H3"
    (rng / "WebdynSunPM").mkdir(parents=True)
    (rng / "WebdynSun").mkdir()
    (rng / "WebdynSunPM" / "H3.csv").write_text(
        "Modbus;Inverter;FoxESS;H3;;;;;;;\r\n"
        "1;3;31000;U16;;reserve;;1.000000;0.000000;'\x25;4\r\n"
        "2;3;46501;I32;;Today\x92s limit;CMD_P_AC_SET_ABS;1.000000;0.000000;W;4\r\n",
        encoding="utf-8",
    )
    (rng / "WebdynSun" / "H3.ini").write_text("[definition]\n", encoding="utf-8")

    errors = validate_foxess_catalog(prod)

    assert any("Legacy_Old" in error for error in errors)
    assert any("placeholder 'reserve'" in error for error in errors)
    assert any("unit starts with quote" in error for error in errors)
    assert any("unsafe control character" in error for error in errors)
    assert any("non-write action" in error for error in errors)
