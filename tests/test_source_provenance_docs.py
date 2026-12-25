"""Tests for per-manufacturer README_DOC.md provenance & manifest verification."""

from __future__ import annotations

import json
from pathlib import Path

from DefFileGenerator.catalog_service import verify_sources_manifest

REPO_ROOT = Path(__file__).resolve().parents[1]


def test_every_manufacturer_has_readme_doc_and_manifest_passes() -> None:
    sources_dir = REPO_ROOT / "sources"
    production_dir = REPO_ROOT / "production"

    res = verify_sources_manifest(sources_dir, production_dir)
    assert res.passed, (
        f"Manifest verification failed: missing={res.missing_files}, "
        f"mismatch={res.hash_mismatches}, unindexed={res.unindexed_files}, "
        f"missing_defs={res.missing_definitions}"
    )

    manifest = json.loads((sources_dir / "MANIFEST.json").read_text(encoding="utf-8"))
    for doc_entry in manifest["documents"]:
        assert doc_entry.get("document_role") in {
            "primary_spec",
            "sunspec_pics",
            "telemetry",
            "datasheet_reference",
        }

    for mfg_dir in sorted(p for p in sources_dir.iterdir() if p.is_dir()):
        doc = mfg_dir / "README_DOC.md"
        assert doc.is_file(), f"Missing sources README_DOC.md for {mfg_dir.name}"
        text = doc.read_text(encoding="utf-8")
        assert "README_DOC.md" in text
        assert "## 1. Spécifications Modbus / SunSpec" in text

    for mfg_dir in sorted(p for p in production_dir.iterdir() if p.is_dir()):
        doc = mfg_dir / "README_DOC.md"
        assert doc.is_file(), f"Missing production README_DOC.md for {mfg_dir.name}"
        text = doc.read_text(encoding="utf-8")
        assert "README_DOC.md" in text
        assert "| Catégorie | Registres |" in text
        data_rows = [ln for ln in text.splitlines() if ln.startswith("| **") and "| `" in ln]
        assert data_rows, f"Expected definition rows in {doc}"
        for row in data_rows:
            cols = [c.strip() for c in row.strip("|").split("|")]
            reg_str = cols[2].strip("` ")
            assert reg_str.isdigit() and int(reg_str) > 0, (
                f"Expected positive register count in {doc}: {row}"
            )

    catalog_data = json.loads((production_dir / "CATALOG.json").read_text(encoding="utf-8"))
    by_name = {item["filename"]: item["registers"] for item in catalog_data["items"]}
    abb_doc = (production_dir / "ABB" / "README_DOC.md").read_text(encoding="utf-8")
    assert f"`{by_name['INV_ABB_10.5_Generic.csv']}`" in abb_doc


def test_every_production_vendor_accounted_for_in_manifest_and_sources_md() -> None:
    """Verify 100% of production/ vendors are either source-linked or explicitly classified."""
    sources_dir = REPO_ROOT / "sources"
    production_dir = REPO_ROOT / "production"

    manifest = json.loads((sources_dir / "MANIFEST.json").read_text(encoding="utf-8"))
    linked_mfgs = {
        str(doc["manufacturer"]).casefold()
        for doc in manifest["documents"]
        if isinstance(doc, dict) and doc.get("manufacturer")
    }
    linked_defs = {
        str(df).casefold()
        for doc in manifest["documents"]
        if isinstance(doc, dict)
        for df in (doc.get("definitions_generated") or [])
    }

    unlinked = manifest.get("unlinked_legacy_vendors")
    assert isinstance(unlinked, list) and unlinked
    unlinked_by_mfg = {entry["manufacturer"]: entry for entry in unlinked}
    assert len(unlinked_by_mfg) == len(unlinked)
    for entry in unlinked:
        assert entry["classification"] != "unclassified_legacy", entry
        assert entry["reason"].strip()
        assert entry["production_ranges"]

    prod_mfgs = {p.name for p in production_dir.iterdir() if p.is_dir()}
    for mfg in sorted(prod_mfgs):
        mfg_dir = production_dir / mfg
        csv_names = {p.name.casefold() for p in mfg_dir.glob("*/WebdynSunPM/*.csv")}
        is_linked = mfg.casefold() in linked_mfgs or bool(csv_names & linked_defs)
        if is_linked:
            assert mfg not in unlinked_by_mfg, (
                f"{mfg} is linked but also in unlinked_legacy_vendors"
            )
        else:
            assert mfg in unlinked_by_mfg, (
                f"{mfg} is missing from both documents and unlinked_legacy_vendors"
            )

    sources_md = (production_dir / "SOURCES.md").read_text(encoding="utf-8")
    assert "## Legacy & Restricted-Source Vendors (Unlinked Historical Catalog)" in sources_md
    for mfg in unlinked_by_mfg:
        assert f"| **{mfg}** |" in sources_md
