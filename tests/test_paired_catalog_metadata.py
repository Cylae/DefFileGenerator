"""Catalog metadata regression for the paired production directory layout."""

import hashlib
import json
from pathlib import Path

import pytest

from DefFileGenerator.versioning import update_range_versions
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini
from scripts import generate_definitions_catalog, rebuild_production


@pytest.mark.parametrize("category_path", [(), ("Meter",)])
def test_machine_catalog_indexes_paired_definitions_and_skips_source_csvs(
    tmp_path: Path,
    category_path: tuple[str, ...],
) -> None:
    root = tmp_path / "production"
    range_dir = (root / "Acme_Test").joinpath(*category_path, "Model_A")
    definition = range_dir / "WebdynSunPM" / "MET_Acme_Test_Model_A_Generic.csv"
    source = range_dir / "sources" / "table.csv"
    for path in (definition, source):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(
            "Modbus;Meter;Acme Test;Model A\n1;3;10;U16;;Power;;1;0;W;4\n",
            encoding="utf-8",
        )

    artifact = generate_definitions_catalog.write_production_machine_catalog(root)
    initial_bytes = artifact.read_bytes()
    catalog = json.loads(initial_bytes)

    assert catalog["total_files"] == 1
    assert catalog["prefixes"] == {"MET": 1}
    assert catalog["items"] == catalog["definitions"]
    item = catalog["items"][0]
    assert item["path"] == definition.relative_to(root).as_posix()
    assert item["manufacturer"] == "Acme_Test"
    assert item["category"] == "Meter"
    assert item["model"] == "Model_A"
    assert item["registers"] == 1

    generate_definitions_catalog.write_production_machine_catalog(root)
    assert artifact.read_bytes() == initial_bytes


def test_rebuild_applies_source_override_and_preserves_version_history(tmp_path: Path) -> None:
    baseline = tmp_path / "baseline"
    original_range = baseline / "Vendor" / "Family"
    filename = "MET_Vendor_Family_Generic.csv"
    csv_key = f"WebdynSunPM/{filename}"
    ini_key = "WebdynSun/MET_Vendor_Family_Generic.ini"
    original_csv = original_range / csv_key
    original_ini = original_range / ini_key
    original_csv.parent.mkdir(parents=True)
    original_ini.parent.mkdir()
    original = b"Modbus;Meter;Vendor;Family;;;;;;;\r\n1;3;10;U16;;Power;P_AC;1;0;W;4\r\n"
    original_csv.write_bytes(original)
    assert convert_sunpm_csv_to_webdynsun_ini(original_csv, original_ini)[0]

    source = tmp_path / "sources" / "Vendor" / "Meter manual.pdf"
    source.parent.mkdir(parents=True)
    source_bytes = b"Manufacturer register map"
    source.write_bytes(source_bytes)
    previous = update_range_versions(
        original_range,
        archived_sources=[
            {
                "filename": source.name,
                "sha256": hashlib.sha256(source_bytes).hexdigest(),
                "size_bytes": len(source_bytes),
            }
        ],
    )

    overrides = tmp_path / "overrides"
    override_csv = overrides / "Vendor" / "Meter" / "Family" / csv_key
    override_csv.parent.mkdir(parents=True)
    updated = original + b"2;3;11;U16;;Grid frequency;FREQ;0.1;0;Hz;4\r\n"
    override_csv.write_bytes(updated)

    output = tmp_path / "production"
    counts = rebuild_production.rebuild_production(baseline, output, overrides=overrides)
    assert (counts.pairs, counts.overrides, counts.archived_source_ranges) == (1, 1, 1)
    rebuilt_range = output / "Vendor" / "Meter" / "Family"
    assert (rebuilt_range / csv_key).read_bytes() == updated
    assert verify_webdynsun_ini(rebuilt_range / ini_key)[0]
    manifest = json.loads((rebuilt_range / "VERSIONS.json").read_text(encoding="utf-8"))
    assert manifest["manufacturer"] == "Vendor"
    assert manifest["category"] == "Meter"
    assert manifest["files"][ini_key]["register_count"] == 2
    assert manifest["files"][csv_key]["history"][:-1] == previous["files"][csv_key]["history"]
    assert manifest["files"][csv_key]["version"] == "1.0.1"
    assert "sources/Vendor/Meter%20manual.pdf" in (rebuilt_range / "README.md").read_text(
        encoding="utf-8"
    )
    assert original_csv.read_bytes() == original
    assert source.read_bytes() == source_bytes

    invalid_output = tmp_path / "invalid-production"
    override_csv.write_bytes(original + b"2;broken\r\n")
    assert (
        rebuild_production.main(
            [
                "--baseline",
                str(baseline),
                "--overrides",
                str(overrides),
                "--output",
                str(invalid_output),
            ]
        )
        == 1
    )
    assert not invalid_output.exists()
    assert original_csv.read_bytes() == original
