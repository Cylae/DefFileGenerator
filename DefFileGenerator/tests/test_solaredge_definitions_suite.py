"""
Comprehensive Apollo-Standard Test Suite for SolarEdge Definitions Engine.
"""

from pathlib import Path

import pytest

from DefFileGenerator.solaredge_definitions_engine import SolarEdgeDefinitionsEngine

REPO_ROOT = Path(__file__).resolve().parent.parent.parent


@pytest.fixture(scope="module")
def solaredge_engine() -> SolarEdgeDefinitionsEngine:
    return SolarEdgeDefinitionsEngine()


@pytest.fixture(scope="module")
def solaredge_models(solaredge_engine: SolarEdgeDefinitionsEngine) -> dict:
    return solaredge_engine.get_model_definitions(REPO_ROOT)


def test_solaredge_models_coverage(solaredge_models: dict) -> None:
    """Verify that all core SolarEdge models are discovered and loaded."""
    expected_models = {
        "SE33.3K_SunSpec",
        "SE25K_SunSpec",
        "SunSpec_Generic",
        "66KW",
        "EnhancedPowerControl",
        "ActivePowerControl",
        "SE_Series",
        "SE-MTR-3Y-400V-A",
        "SE33.3K",
        "FromIndia",
        "Modbus",
        "Sunspec",
        "STEPGUIDEL_SunSpec",
        "EnhancedPowerControlBlock",
    }
    assert expected_models.issubset(set(solaredge_models.keys()))


def test_solaredge_5_pillars_certification(solaredge_models: dict, tmp_path: Path) -> None:
    """Verify that each SolarEdge model satisfies the 5 Apollo-standard pillars."""
    engine = SolarEdgeDefinitionsEngine()
    for model_key, (category, out_filename, regs) in solaredge_models.items():
        assert len(regs) > 0, f"Model {model_key} has 0 registers"
        test_file = tmp_path / out_filename
        engine.write_definition_file(test_file, category, model_key, regs)

        raw = test_file.read_bytes()
        # Pillar 1 & 2: UTF-8 without BOM, CRLF
        assert not raw.startswith(b"\xef\xbb\xbf"), f"BOM detected in {out_filename}"
        assert raw.endswith(b"\r\n"), f"Missing CRLF in {out_filename}"
        assert not raw.endswith(b"\r\r\n"), f"Double CR detected in {out_filename}"
        stripped = raw.replace(b"\r\n", b"")
        assert b"\n" not in stripped, f"Isolated LF in {out_filename}"
        assert b"\r" not in stripped, f"Isolated CR in {out_filename}"

        # Pillar 3: 11 columns
        lines = raw.decode("utf-8").splitlines()
        header = lines[0].split(";")
        assert len(header) == 11, f"Header of {out_filename} has {len(header)} cols"
        assert header[0] == "Modbus"
        assert header[2] == "SolarEdge"

        for idx, line in enumerate(lines[1:], 1):
            cols = line.split(";")
            assert len(cols) == 11, f"Row {idx} in {out_filename} has {len(cols)} cols"
            assert cols[0] == str(idx), f"Index mismatch at row {idx}"
            assert cols[1] in ("1", "2", "3", "4"), f"Invalid FC {cols[1]} at row {idx}"
            assert cols[10] in ("0", "1", "2", "4", "6", "7", "8", "9", "10"), (
                f"Invalid Action {cols[10]} at row {idx}"
            )


def test_solaredge_generation(solaredge_engine: SolarEdgeDefinitionsEngine, tmp_path: Path) -> None:
    """Verify that generation populates all mirror directories without errors."""
    generated = solaredge_engine.generate_all(REPO_ROOT, output_root=tmp_path)
    assert len(generated) >= 8
    for p in generated:
        assert p.exists()
        assert p.stat().st_size > 0
        assert p.is_relative_to(tmp_path)


def test_solaredge_loader_preserves_extended_actions_and_types(tmp_path: Path) -> None:
    """Loader must not downgrade valid write actions or special register types."""
    source = tmp_path / "source.csv"
    source.write_text(
        "Modbus;Inverter;SolarEdge;Fixture;;;;;;;\n1;3;40001;F32_W;;Power;PWR;1.0;0.0;W;8\n",
        encoding="utf-8",
    )
    register = SolarEdgeDefinitionsEngine.load_source_csv(source)[0]
    assert register.data_type == "F32_W"
    assert register.action == "8"


def test_solaredge_loader_rejects_malformed_rows(tmp_path: Path) -> None:
    """Malformed source rows must fail closed instead of receiving defaults."""
    source = tmp_path / "source.csv"
    source.write_text(
        "Modbus;Inverter;SolarEdge;Fixture;;;;;;;\n1;3;40001;U16;;Power;PWR;not-a-number;0.0;W;4\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="non-numeric coefficients"):
        SolarEdgeDefinitionsEngine.load_source_csv(source)


@pytest.mark.parametrize(
    ("fields", "message"),
    [
        ("3;40001;U16;;Power;PWR;NaN;0;W;4", "non-finite"),
        ("3;40001;U16;;Power;PWR;1;1e999;W;4", "non-finite"),
        ("3;65535;U32;;Power;PWR;1;0;W;4", "invalid address"),
        ("3;40001;bogus;;Power;PWR;1;0;W;4", "invalid data type"),
    ],
)
def test_solaredge_loader_rejects_invalid_register_values(
    tmp_path: Path, fields: str, message: str
) -> None:
    source = tmp_path / "source.csv"
    source.write_text(f"Modbus;Inverter;SolarEdge;Fixture;;;;;;;\n1;{fields}\n", encoding="utf-8")
    with pytest.raises(ValueError, match=message):
        SolarEdgeDefinitionsEngine.load_source_csv(source)


def test_solaredge_loader_rejects_corrupted_address_encoding(tmp_path: Path) -> None:
    source = tmp_path / "source.csv"
    source.write_bytes(
        b"Modbus;Inverter;SolarEdge;Fixture;;;;;;;\n1;3;40\xff001;U16;;Power;PWR;1;0;W;4\n"
    )
    with pytest.raises(UnicodeDecodeError):
        SolarEdgeDefinitionsEngine.load_source_csv(source)
