#!/usr/bin/env python3
"""
Catalog, Sources Deduplication, and Provenance Integrity Suite.
Verifies:
  1. Single-source-of-truth production/ 1:1 CSV + INI pairing and zero embedded sources/ dirs
  2. Zero duplicate SHA-256 blobs inside centralized sources/ and 100% MANIFEST.json integrity
  3. Presence of all 21 HD wiring plates under docs/images/
  4. Runtime source manifest scanner behavior for Dyness protocol CSV
"""

import hashlib
import json
from pathlib import Path

import pytest

from DefFileGenerator.project_layout import ProjectLayout
from scripts import import_and_organize_sources


def test_production_has_no_embedded_sources_and_pairs_all_ini() -> None:
    root = Path(__file__).resolve().parents[1]
    production = root / "production"
    embedded_sources = [p for p in production.rglob("*") if p.is_dir() and p.name == "sources"]
    assert not embedded_sources, (
        f"Unexpected embedded sources/ directories in production: {embedded_sources[:5]}"
    )

    csvs = sorted(production.glob("*/*/WebdynSunPM/*.csv"))
    assert len(csvs) >= 1200
    for csv_path in csvs:
        ini_path = csv_path.parent.parent / "WebdynSun" / csv_path.with_suffix(".ini").name
        assert ini_path.is_file(), f"Missing companion WebdynSun .ini for {csv_path}"


def test_wiring_plates_present_without_committed_range_pngs() -> None:
    root = Path(__file__).resolve().parents[1]
    images = root / "docs" / "images"
    plates = sorted(images.glob("*.png"))
    assert len(plates) == 21
    assert not (images / "ranges").exists()


def test_sources_manifest_integrity_and_deduplication() -> None:
    """Verify every MANIFEST.json entry matches disk and zero duplicate source blobs exist."""
    manifest_file = Path("sources/MANIFEST.json")
    assert manifest_file.is_file(), "Missing sources/MANIFEST.json"

    data = json.loads(manifest_file.read_text(encoding="utf-8"))
    assert "documents" in data
    assert data["total_documents"] >= 100

    seen_shas: dict[str, str] = {}
    for doc in data["documents"]:
        rel_path = Path(doc["relative_path"])
        assert rel_path.is_file(), f"Document file missing on disk: {rel_path}"
        actual_size = rel_path.stat().st_size
        assert actual_size == doc["size_bytes"], f"Size mismatch for {rel_path}"

        actual_sha = hashlib.sha256(rel_path.read_bytes()).hexdigest()
        assert actual_sha == doc["sha256"], f"SHA-256 hash mismatch for {rel_path}"
        assert actual_sha not in seen_shas, (
            f"Duplicate SHA-256 in sources/MANIFEST.json: {rel_path} duplicates {seen_shas[actual_sha]}"
        )
        seen_shas[actual_sha] = rel_path.as_posix()

    # Also check zero duplicate SHA-256 blobs across all source files on disk under sources/
    disk_shas: dict[str, str] = {}
    for file_path in sorted(Path("sources").rglob("*")):
        if not file_path.is_file():
            continue
        rel = file_path.as_posix()
        if rel in ("sources/MANIFEST.json", "sources/README.md"):
            continue
        sha = hashlib.sha256(file_path.read_bytes()).hexdigest()
        assert sha not in disk_shas, (
            f"Duplicate file bytes in sources/: {rel} matches {disk_shas[sha]}"
        )
        disk_shas[sha] = rel


def test_regenerated_manifest_indexes_dyness_runtime_source(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    layout = ProjectLayout(tmp_path)
    csv_path = layout.dyness_protocol
    csv_path.parent.mkdir(parents=True)
    raw = b"Address,Name\r\n100,Current\r\n"
    csv_path.write_bytes(raw)

    monkeypatch.setattr(import_and_organize_sources, "WORKSPACE_DIR", tmp_path)
    monkeypatch.setattr(import_and_organize_sources, "SOURCES_DIR", layout.sources)
    monkeypatch.setattr(import_and_organize_sources, "PRODUCTION_DIR", layout.production)
    documents = import_and_organize_sources.scan_and_index_sources()

    assert len(documents) == 1
    source = documents[0]
    assert source["document_id"] == "SRC-DYN-PROTOCOL-CSV"
    assert tmp_path / source["relative_path"] == csv_path
    assert source["sha256"] == hashlib.sha256(raw).hexdigest()
    assert source["size_bytes"] == len(raw)
