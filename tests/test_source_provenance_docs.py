"""Tests for per-manufacturer README_DOC.md provenance & manifest verification."""

from __future__ import annotations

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

    for mfg_dir in sorted(p for p in sources_dir.iterdir() if p.is_dir()):
        doc = mfg_dir / "README_DOC.md"
        assert doc.is_file(), f"Missing sources README_DOC.md for {mfg_dir.name}"
        assert "README_DOC.md" in doc.read_text(encoding="utf-8")

    for mfg_dir in sorted(p for p in production_dir.iterdir() if p.is_dir()):
        doc = mfg_dir / "README_DOC.md"
        assert doc.is_file(), f"Missing production README_DOC.md for {mfg_dir.name}"
        assert "README_DOC.md" in doc.read_text(encoding="utf-8")
