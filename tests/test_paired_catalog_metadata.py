"""Catalog metadata regression for the paired production directory layout."""

import json
from pathlib import Path

from scripts import generate_definitions_catalog


def test_machine_catalog_indexes_paired_definitions_and_skips_source_csvs(
    tmp_path: Path,
) -> None:
    root = tmp_path / "production"
    range_dir = root / "Acme_Test" / "Model_A"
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
    assert item["model"] == "Model_A"
    assert item["registers"] == 1

    generate_definitions_catalog.write_production_machine_catalog(root)
    assert artifact.read_bytes() == initial_bytes
