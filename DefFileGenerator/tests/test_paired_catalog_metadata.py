"""Catalog metadata regression for the paired directory layout."""

import json
from pathlib import Path

import pytest

from scripts import build_production_suite, reorganize_repo


def test_machine_catalog_indexes_paired_definitions_and_skips_source_csvs(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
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
    monkeypatch.setattr(build_production_suite, "PROD_DIR", root)

    build_production_suite.generate_production_catalog([])
    artifact = root / "CATALOG.json"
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

    build_production_suite.generate_production_catalog([])
    assert artifact.read_bytes() == initial_bytes


def test_catalog_source_refresh_preserves_provenance(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    root = tmp_path / "catalog"
    for name in ("Current", "Legacy_Exact"):
        range_dir = root / "Vendor" / name
        (range_dir / "WebdynSunPM").mkdir(parents=True)
        sources = range_dir / "sources"
        sources.mkdir()
        (sources / "NOTES.md").write_text(f"Provenance for {name}", encoding="utf-8")
        (sources / "stored.pdf").write_bytes(b"existing source")

    resolved_ranges: list[str] = []

    def resolve_sources(
        manufacturer: str,
        range_name: str,
        csv_names: list[str],
        local_index: dict[str, list[Path]],
        share_checked: dict[str, list[Path]],
    ) -> list[Path]:
        assert manufacturer == "Vendor"
        resolved_ranges.append(range_name)
        return []

    monkeypatch.setattr(reorganize_repo, "_find_matching_sources", resolve_sources)
    assert reorganize_repo.populate_sources_for_root(root, {}, {}) == 0
    assert resolved_ranges == ["Current"]
    assert not (root / "Vendor/Current/sources/stored.pdf").exists()
    assert (root / "Vendor/Legacy_Exact/sources/stored.pdf").read_bytes() == b"existing source"
    for name in ("Current", "Legacy_Exact"):
        sources = root / "Vendor" / name / "sources"
        note = f"Provenance for {name}"
        assert (sources / "NOTES.md").read_text(encoding="utf-8") == note
        assert note in (sources / "README.md").read_text(encoding="utf-8")
