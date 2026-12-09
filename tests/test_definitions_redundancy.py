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
import subprocess
from pathlib import Path

import pytest

from DefFileGenerator.io_utils import iter_definition_csvs
from DefFileGenerator.project_layout import ProjectLayout
from scripts import import_and_organize_sources


def test_production_has_no_embedded_sources_and_pairs_all_ini() -> None:
    root = Path(__file__).resolve().parents[1]
    production = root / "production"
    embedded_sources = [p for p in production.rglob("*") if p.is_dir() and p.name == "sources"]
    assert not embedded_sources, (
        f"Unexpected embedded sources/ directories in production: {embedded_sources[:5]}"
    )

    csvs = iter_definition_csvs(production, "WebdynSunPM/*.csv")
    assert len(csvs) >= 600
    for csv_path in csvs:
        ini_path = csv_path.parent.parent / "WebdynSun" / csv_path.with_suffix(".ini").name
        assert ini_path.is_file(), f"Missing companion WebdynSun .ini for {csv_path}"


@pytest.mark.parametrize("category_path", [(), ("Meter",)])
def test_source_index_supports_both_production_layouts(
    tmp_path: Path, category_path: tuple[str, ...]
) -> None:
    production = tmp_path / "production"
    range_dir = (production / "Vendor").joinpath(*category_path, "Family")
    range_dir.mkdir(parents=True)
    definition = "MET_Vendor_Family_Generic.csv"
    source_hash = hashlib.sha256(b"source register map").hexdigest()
    (range_dir / "VERSIONS.json").write_text(
        json.dumps(
            {
                "files": {f"WebdynSunPM/{definition}": {"target": "WebdynSunPM"}},
                "sources": [{"filename": "protocol.pdf", "sha256": source_hash}],
            }
        ),
        encoding="utf-8",
    )

    by_hash, by_name = import_and_organize_sources.build_versions_source_index(production)

    assert by_hash == {source_hash: {definition}}
    assert by_name == {("vendor", "protocol.pdf"): {definition}}


def test_wiring_plates_present_without_committed_range_pngs() -> None:
    root = Path(__file__).resolve().parents[1]
    images = root / "docs" / "images"
    plates = sorted(images.glob("*.png"))
    assert len(plates) == 21
    if (root / ".git").exists():
        tracked_ranges = subprocess.check_output(
            ["git", "ls-files", "docs/images/ranges"],
            cwd=str(root),
            text=True,
            encoding="utf-8",
        ).strip()
        assert tracked_ranges == "", (
            f"Per-range PNGs must never be tracked in Git: {tracked_ranges}"
        )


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
    manifest = layout.sources / "MANIFEST.json"
    original = manifest.read_bytes()
    assert import_and_organize_sources.scan_and_index_sources() == documents
    assert manifest.read_bytes() == original


def test_source_import_reuses_existing_exact_and_eol_variants(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    layout = ProjectLayout(tmp_path)
    share = tmp_path / "share"
    share.mkdir()
    canonical = layout.sources / "Vendor" / "existing.csv"
    canonical.parent.mkdir(parents=True)
    canonical.write_bytes(b"Address,Name\r\n100,Current\r\n")
    inputs = {
        "exact.csv": canonical.read_bytes(),
        "alternate.csv": b"Address,Name\n100,Current\n",
        "registers.csv": b"Address,Name\r\n101,Power\r\n",
    }
    for name, content in inputs.items():
        (share / name).write_bytes(content)

    monkeypatch.setenv("ENABLE_NETWORK_SHARE_TESTS", "1")
    monkeypatch.setattr(import_and_organize_sources, "WORKSPACE_DIR", tmp_path)
    monkeypatch.setattr(import_and_organize_sources, "SOURCES_DIR", layout.sources)
    monkeypatch.setattr(import_and_organize_sources, "NETWORK_SHARE", share)
    monkeypatch.setattr(
        import_and_organize_sources,
        "SOURCES_MAPPING",
        [(name, "Vendor/Meter/Family") for name in inputs],
    )

    for _ in range(2):
        assert import_and_organize_sources.copy_sources()
        files = {
            path.relative_to(layout.sources).as_posix()
            for path in layout.sources.rglob("*")
            if path.is_file()
        }
        assert files == {"Vendor/existing.csv", "Vendor/registers.csv"}
    assert canonical.read_bytes() == inputs["exact.csv"]
    assert (canonical.parent / "registers.csv").read_bytes() == inputs["registers.csv"]
    assert {name: (share / name).read_bytes() for name in inputs} == inputs


def test_source_import_rejects_same_name_with_different_bytes(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    layout = ProjectLayout(tmp_path)
    share = tmp_path / "share"
    share.mkdir()
    canonical = layout.sources / "Vendor" / "source.txt"
    canonical.parent.mkdir(parents=True)
    canonical.write_bytes(b"revision A")
    incoming = share / canonical.name
    incoming.write_bytes(b"revision B")
    monkeypatch.setenv("ENABLE_NETWORK_SHARE_TESTS", "1")
    monkeypatch.setattr(import_and_organize_sources, "WORKSPACE_DIR", tmp_path)
    monkeypatch.setattr(import_and_organize_sources, "SOURCES_DIR", layout.sources)
    monkeypatch.setattr(import_and_organize_sources, "NETWORK_SHARE", share)
    monkeypatch.setattr(
        import_and_organize_sources, "SOURCES_MAPPING", [(canonical.name, "Vendor")]
    )

    assert import_and_organize_sources.copy_sources() is False
    assert list(canonical.parent.iterdir()) == [canonical]
    assert canonical.read_bytes() == b"revision A"
    assert incoming.read_bytes() == b"revision B"


def test_index_only_does_not_invoke_source_import(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    layout = ProjectLayout(tmp_path)
    layout.sources.mkdir()
    layout.production.mkdir()
    readme = layout.production / "README.md"
    readme.write_bytes(b"# Production\n")

    def fail_if_called() -> bool:
        pytest.fail("Index-only mode called the network importer")

    monkeypatch.setenv("ENABLE_NETWORK_SHARE_TESTS", "1")
    monkeypatch.setattr(import_and_organize_sources, "WORKSPACE_DIR", tmp_path)
    monkeypatch.setattr(import_and_organize_sources, "SOURCES_DIR", layout.sources)
    monkeypatch.setattr(import_and_organize_sources, "PRODUCTION_DIR", layout.production)
    monkeypatch.setattr(import_and_organize_sources, "copy_sources", fail_if_called)

    assert import_and_organize_sources.main(["--index-only"]) == 0
    assert (layout.sources / "MANIFEST.json").is_file()
    assert (layout.production / "SOURCES.md").is_file()
    assert readme.read_bytes() == b"# Production\n"


def test_manifest_rejects_duplicate_sources_without_replacing_existing_manifest(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    layout = ProjectLayout(tmp_path)
    source = layout.sources / "Vendor" / "original.csv"
    source.parent.mkdir(parents=True)
    source.write_bytes(b"Address,Name\r\n100,Current\r\n")
    monkeypatch.setattr(import_and_organize_sources, "WORKSPACE_DIR", tmp_path)
    monkeypatch.setattr(import_and_organize_sources, "SOURCES_DIR", layout.sources)
    monkeypatch.setattr(import_and_organize_sources, "PRODUCTION_DIR", layout.production)

    import_and_organize_sources.scan_and_index_sources()
    manifest = layout.sources / "MANIFEST.json"
    original = manifest.read_bytes()
    source.with_name("variant.csv").write_bytes(b"Address,Name\n100,Current\n")

    with pytest.raises(ValueError, match=r"Duplicate source: .*variant\.csv.*original\.csv"):
        import_and_organize_sources.scan_and_index_sources()
    assert manifest.read_bytes() == original


@pytest.mark.parametrize("skip_worktree", [False, True])
def test_source_index_refuses_incomplete_checkout_before_writing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, skip_worktree: bool
) -> None:
    layout = ProjectLayout(tmp_path)
    source = layout.sources / "Vendor" / "protocol.csv"
    source.parent.mkdir(parents=True)
    source.write_bytes(b"Address,Name\r\n100,Current\r\n")
    layout.production.mkdir()
    monkeypatch.setattr(import_and_organize_sources, "WORKSPACE_DIR", tmp_path)
    monkeypatch.setattr(import_and_organize_sources, "SOURCES_DIR", layout.sources)
    monkeypatch.setattr(import_and_organize_sources, "PRODUCTION_DIR", layout.production)

    for args in (["init", "-q"], ["add", "--", source.relative_to(tmp_path).as_posix()]):
        subprocess.run(["git", *args], cwd=tmp_path, check=True, capture_output=True, timeout=15)
    import_and_organize_sources.scan_and_index_sources()
    manifest = layout.sources / "MANIFEST.json"
    original = manifest.read_bytes()

    if skip_worktree:
        subprocess.run(
            ["git", "update-index", "--skip-worktree", source.relative_to(tmp_path).as_posix()],
            cwd=tmp_path,
            check=True,
            capture_output=True,
            timeout=15,
        )
    else:
        source.unlink()

    assert import_and_organize_sources.main(["--index-only"]) == 1
    assert manifest.read_bytes() == original
    assert not (layout.production / "SOURCES.md").exists()
