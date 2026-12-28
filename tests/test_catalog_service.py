"""Tests for canonical DefFileGenerator.catalog_service across Python API, CLI, and Web API."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from DefFileGenerator.catalog_service import (
    load_sources_by_manufacturer,
    regenerate_catalog_inis,
    resolve_companion_ini_path,
    search_catalog,
    verify_catalog,
)
from DefFileGenerator.main import main as cli_main
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini
from web import app as web_app_module

VALID_METER_CSV = (
    "Modbus;Meter;Acme;M100;;;;;;;\r\n"
    "1;3;0;U16;;Grid Voltage L1;U_AC_1;0.100000;0.000000;V;4\r\n"
    "2;3;1;U16;;Grid Current L1;I_AC_1;0.010000;0.000000;A;4\r\n"
    "3;3;2;I32;;Total Active Power;P_AC_TOT;1.000000;0.000000;W;4\r\n"
)

VALID_SENSOR_CSV = (
    "Modbus;Sensor;Helio;S50;;;;;;;\r\n"
    "1;4;10;I16;;Global Irradiance;IRRADIANCE;0.100000;0.000000;W/m2;4\r\n"
    "2;4;11;I16;;Ambient Temperature;TEMP_AMBIENT;0.100000;0.000000;C;4\r\n"
)


def _build_sample_catalog(tmp_path: Path) -> tuple[Path, Path]:
    prod = tmp_path / "production"
    sources = tmp_path / "sources"
    sources.mkdir(parents=True, exist_ok=True)

    acme_pm = prod / "Acme" / "M100" / "WebdynSunPM"
    acme_sun = prod / "Acme" / "M100" / "WebdynSun"
    acme_pm.mkdir(parents=True, exist_ok=True)
    acme_sun.mkdir(parents=True, exist_ok=True)
    acme_csv = acme_pm / "MET_Acme_M100.csv"
    acme_csv.write_bytes(VALID_METER_CSV.encode("utf-8"))
    convert_sunpm_csv_to_webdynsun_ini(acme_csv, acme_sun / "MET_Acme_M100.ini", split_64bit=False)

    helio_pm = prod / "Helio" / "S50" / "WebdynSunPM"
    helio_sun = prod / "Helio" / "S50" / "WebdynSun"
    helio_pm.mkdir(parents=True, exist_ok=True)
    helio_sun.mkdir(parents=True, exist_ok=True)
    helio_csv = helio_pm / "SEN_Helio_S50.csv"
    helio_csv.write_bytes(VALID_SENSOR_CSV.encode("utf-8"))
    convert_sunpm_csv_to_webdynsun_ini(
        helio_csv, helio_sun / "SEN_Helio_S50.ini", split_64bit=False
    )

    manifest = {
        "schema_version": "2.0.0",
        "documents": [
            {
                "manufacturer": "Acme",
                "relative_path": "sources/Acme/Acme_M100_Manual.pdf",
                "definitions_generated": ["MET_Acme_M100.csv"],
            },
            {
                "manufacturer": "Helio",
                "relative_path": "sources/Helio/Helio_S50_Datasheet.pdf",
                "definitions_generated": [],
            },
        ],
    }
    (sources / "MANIFEST.json").write_text(json.dumps(manifest), encoding="utf-8")
    return prod, sources


def test_resolve_companion_ini_path_handles_sunpm_and_flat_layouts(tmp_path: Path) -> None:
    sunpm_csv = tmp_path / "Acme" / "M100" / "WebdynSunPM" / "MET_Acme_M100.csv"
    assert (
        resolve_companion_ini_path(sunpm_csv)
        == tmp_path / "Acme" / "M100" / "WebdynSun" / "MET_Acme_M100.ini"
    )
    flat_csv = tmp_path / "flat" / "MET_Acme_M100.csv"
    assert resolve_companion_ini_path(flat_csv) == tmp_path / "flat" / "MET_Acme_M100.ini"


def test_search_catalog_filters_and_attaches_provenance(tmp_path: Path) -> None:
    prod, sources = _build_sample_catalog(tmp_path)

    full = search_catalog(prod, sources_dir=sources)
    assert full.total_definitions == 2
    assert full.matched_count == 2
    assert full.manufacturers_count == 2
    by_name = {entry.filename: entry for entry in full.entries}
    assert by_name["MET_Acme_M100.csv"].has_ini is True
    assert by_name["SEN_Helio_S50.csv"].provenance_status == "legacy_unlinked"
    assert by_name["MET_Acme_M100.csv"].provenance_status == "verified_primary"
    assert by_name["MET_Acme_M100.csv"].registers == 3
    assert by_name["MET_Acme_M100.csv"].source_documents == ("sources/Acme/Acme_M100_Manual.pdf",)
    assert by_name["SEN_Helio_S50.csv"].source_documents == (
        "sources/Helio/Helio_S50_Datasheet.pdf",
    )

    filtered = search_catalog(prod, sources_dir=sources, prefix="MET", min_registers=3)
    assert filtered.matched_count == 1
    assert filtered.entries[0].filename == "MET_Acme_M100.csv"

    queried = search_catalog(prod, sources_dir=sources, query="helio", limit=1)
    assert queried.matched_count == 1
    assert queried.entries[0].manufacturer == "Helio"


def test_search_catalog_rejects_invalid_boundaries(tmp_path: Path) -> None:
    prod, _sources = _build_sample_catalog(tmp_path)
    with pytest.raises(ValueError, match="Invalid prefix"):
        search_catalog(prod, prefix="NOPE")
    with pytest.raises(ValueError, match="min_registers"):
        search_catalog(prod, min_registers=-1)
    with pytest.raises(ValueError, match="limit"):
        search_catalog(prod, limit=0)


def test_load_sources_handles_missing_or_corrupt_manifest(tmp_path: Path) -> None:
    assert load_sources_by_manufacturer(None) == {}
    assert load_sources_by_manufacturer(tmp_path / "missing") == {}
    bad_dir = tmp_path / "bad_sources"
    bad_dir.mkdir()
    (bad_dir / "MANIFEST.json").write_text("{not valid json", encoding="utf-8")
    assert load_sources_by_manufacturer(bad_dir) == {}


def test_verify_and_regenerate_catalog_inis_detects_stale_and_repairs(tmp_path: Path) -> None:
    prod, _sources = _build_sample_catalog(tmp_path)
    clean_verify = verify_catalog(prod, strict_crlf=True, check_ini_parity=True)
    assert clean_verify.passed is True
    assert clean_verify.valid_csvs == 2
    assert clean_verify.stale_inis == 0
    assert clean_verify.missing_inis == 0

    # Corrupt companion INI with stale whitespace comment (still valid INI syntax, but stale vs CSV)
    acme_ini = prod / "Acme" / "M100" / "WebdynSun" / "MET_Acme_M100.ini"
    acme_ini.write_bytes(b"# stale comment\r\n" + acme_ini.read_bytes())

    stale_verify = verify_catalog(prod, strict_crlf=True, check_ini_parity=True)
    assert stale_verify.passed is False
    assert stale_verify.stale_inis == 1

    # Dry-run check detects 1 stale file without mutating disk
    dry = regenerate_catalog_inis(prod, check_only=True)
    assert dry.stale == 1
    assert dry.updated == 0
    assert dry.errors == 0

    # Real regeneration repairs the stale INI deterministically
    repaired = regenerate_catalog_inis(prod, check_only=False)
    assert repaired.updated == 1
    assert repaired.up_to_date == 1
    assert repaired.errors == 0

    after_verify = verify_catalog(prod, strict_crlf=True, check_ini_parity=True)
    assert after_verify.passed is True


def test_cli_catalog_subcommands_end_to_end(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    prod, sources = _build_sample_catalog(tmp_path)

    cli_main(
        [
            "catalog",
            "search",
            "--path",
            str(prod),
            "--sources-dir",
            str(sources),
            "--prefix",
            "SEN",
            "--json",
        ]
    )
    out = json.loads(capsys.readouterr().out)
    assert out["matched_count"] == 1
    assert out["entries"][0]["filename"] == "SEN_Helio_S50.csv"
    assert out["entries"][0]["source_documents"] == ["sources/Helio/Helio_S50_Datasheet.pdf"]

    cli_main(["catalog", "verify", "--path", str(prod), "--json"])
    verify_out = json.loads(capsys.readouterr().out)
    assert verify_out["passed"] is True
    assert verify_out["valid_csvs"] == 2

    cli_main(["catalog", "regenerate-ini", "--path", str(prod), "--check", "--json"])
    regen_out = json.loads(capsys.readouterr().out)
    assert regen_out["up_to_date"] == 2
    assert regen_out["stale"] == 0


def test_web_api_catalog_matches_cli_core_interoperability(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    prod, sources = _build_sample_catalog(tmp_path)
    (sources / "Acme").mkdir(parents=True, exist_ok=True)
    (sources / "Helio").mkdir(parents=True, exist_ok=True)
    (sources / "Acme" / "Acme_M100_Manual.pdf").write_bytes(b"%PDF-1.4\nacme")
    (sources / "Helio" / "Helio_S50_Datasheet.pdf").write_bytes(b"%PDF-1.4\nhelio")
    from DefFileGenerator.project_layout import ProjectLayout

    monkeypatch.setattr(web_app_module, "_library_layout", lambda: ProjectLayout(root=tmp_path))
    client = TestClient(web_app_module.app)

    resp_search = client.get("/api/catalog/search", params={"prefix": "MET"})
    assert resp_search.status_code == 200
    payload = resp_search.json()
    assert payload["total_definitions"] == 2
    assert payload["matched_count"] == 1
    assert payload["entries"][0]["filename"] == "MET_Acme_M100.csv"
    assert payload["entries"][0]["source_documents"] == ["sources/Acme/Acme_M100_Manual.pdf"]

    resp_bad = client.get("/api/catalog/search", params={"prefix": "INVALID"})
    assert resp_bad.status_code == 400

    resp_verify = client.get("/api/catalog/verify")
    assert resp_verify.status_code == 200
    vpayload = resp_verify.json()
    assert vpayload["passed"] is True
    assert vpayload["total_csvs"] == 2
    assert vpayload["stale_inis"] == 0

    resp_src = client.get("/api/catalog/sources-verify")
    assert resp_src.status_code == 200
    spayload = resp_src.json()
    assert spayload["passed"] is True
    assert spayload["verified_documents"] == 2


def test_verify_sources_manifest_detects_drift_orphans_and_missing_defs(tmp_path: Path) -> None:
    from DefFileGenerator.catalog_service import verify_sources_manifest

    prod, sources = _build_sample_catalog(tmp_path)
    (sources / "Acme").mkdir(parents=True, exist_ok=True)
    (sources / "Helio").mkdir(parents=True, exist_ok=True)
    (sources / "Acme" / "Acme_M100_Manual.pdf").write_bytes(b"%PDF-1.4\nacme")
    (sources / "Helio" / "Helio_S50_Datasheet.pdf").write_bytes(b"%PDF-1.4\nhelio")
    ok_res = verify_sources_manifest(sources, prod)
    assert ok_res.passed is True
    assert ok_res.verified_documents == 2

    # Unindexed PDF in sources/ should fail
    orphan = sources / "Acme" / "Unindexed_Manual.pdf"
    orphan.write_bytes(b"%PDF-1.4\norphan")
    orphan_res = verify_sources_manifest(sources, prod)
    assert orphan_res.passed is False
    assert "sources/Acme/Unindexed_Manual.pdf" in orphan_res.unindexed_files
    orphan.unlink()

    # Hash drift on an indexed PDF should fail when sha256 is recorded
    import hashlib

    manifest_path = sources / "MANIFEST.json"
    manifest_data = json.loads(manifest_path.read_text(encoding="utf-8"))
    manifest_data["documents"][0]["sha256"] = hashlib.sha256(b"%PDF-1.4\nacme").hexdigest()
    manifest_path.write_text(json.dumps(manifest_data), encoding="utf-8")

    acme_pdf = sources / "Acme" / "Acme_M100_Manual.pdf"
    acme_pdf.write_bytes(b"%PDF-1.4\ntampered")
    drift_res = verify_sources_manifest(sources, prod)
    assert drift_res.passed is False
    assert len(drift_res.hash_mismatches) == 1
