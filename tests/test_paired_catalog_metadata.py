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


def test_every_catalog_pair_matches_ledger_and_classic_renderer():
    import csv
    import hashlib
    import json
    from pathlib import Path

    from DefFileGenerator.webdynsun_ini import render_webdynsun_ini_from_rows

    root = Path(__file__).resolve().parents[1] / "production"
    items = json.loads((root / "CATALOG.json").read_bytes())["items"]
    assert {root / item["path"] for item in items} == set(root.glob("*/*/WebdynSunPM/*.csv"))
    for item in items:
        source = root / item["path"]
        folder = source.parent.parent
        target = folder / "WebdynSun" / source.with_suffix(".ini").name
        versions = json.loads((folder / "VERSIONS.json").read_bytes())["files"]
        for path in (source, target):
            metadata = versions[path.relative_to(folder).as_posix()]
            assert metadata["sha256"] == hashlib.sha256(path.read_bytes()).hexdigest(), path
        with source.open(encoding="utf-8", newline="") as stream:
            rows = list(csv.reader(stream, delimiter=";", strict=True))[1:]
        assert len(rows) == item["registers"] and source.stat().st_size == item["size_bytes"], (
            source
        )
        content, _ = render_webdynsun_ini_from_rows(rows)
        assert content.encode("utf-8") == target.read_bytes(), target


def test_published_maps_exclude_placeholder_registers():
    import csv

    from DefFileGenerator.def_gen import _PLACEHOLDER_NAME

    root = Path(__file__).resolve().parents[1]
    for folder in ("production", "catalog"):
        for path in (root / folder).rglob("*.csv"):
            with path.open(encoding="utf-8", newline="") as stream:
                reader = csv.reader(stream, delimiter=";")
                next(reader)
                for row in reader:
                    assert not _PLACEHOLDER_NAME.fullmatch(row[5].strip()), (path, row)


def test_vendor_meters_and_inverters_regenerate_in_isolation(tmp_path, monkeypatch):
    from DefFileGenerator.production_governor import verify_file_pillars
    from DefFileGenerator.vendors.abb import AbbDefinitionsEngine
    from DefFileGenerator.vendors.carlogavazzi import CarloGavazziDefinitionsEngine
    from DefFileGenerator.vendors.huawei import HuaweiDefinitionsEngine
    from DefFileGenerator.vendors.kaco import KacoDefinitionsEngine
    from DefFileGenerator.vendors.sungrow import SungrowDefinitionsEngine

    monkeypatch.delenv("ENABLE_NETWORK_SHARE_TESTS", raising=False)
    for engine in (
        AbbDefinitionsEngine,
        CarloGavazziDefinitionsEngine,
        HuaweiDefinitionsEngine,
        KacoDefinitionsEngine,
        SungrowDefinitionsEngine,
    ):
        target = tmp_path / engine.__name__
        paths = engine.generate_all(Path(__file__).resolve().parents[1], output_root=target)
        assert paths
        snapshots = {model: path.read_bytes() for model, path in paths.items()}
        regenerated = engine.generate_all(Path(__file__).resolve().parents[1], output_root=target)
        assert set(regenerated) == set(paths)
        for model, path in regenerated.items():
            assert path.is_relative_to(target)
            assert path.read_bytes() == snapshots[model]
            valid, issues = verify_file_pillars(path, strict_crlf=True)
            assert valid, (path.name, issues)
