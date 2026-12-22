"""
Tests for universal file versioning (`DefFileGenerator.versioning`).
"""

from __future__ import annotations

import json
from pathlib import Path

from DefFileGenerator.versioning import update_range_versions


def test_versioning_creates_manifest_and_is_idempotent(tmp_path: Path) -> None:
    """Verify VERSIONS.json creation, idempotency on unchanged files, and patch bump on edit."""
    rng_dir = tmp_path / "SMA" / "Sunny_Tripower_X"
    wpm_dir = rng_dir / "WebdynSunPM"
    wsun_dir = rng_dir / "WebdynSun"
    src_dir = rng_dir / "sources"
    for d in (wpm_dir, wsun_dir, src_dir):
        d.mkdir(parents=True, exist_ok=True)

    csv_file = wpm_dir / "INV_SMA_Sunny_Tripower_X_Generic.csv"
    ini_file = wsun_dir / "INV_SMA_Sunny_Tripower_X_Generic.ini"
    src_file = src_dir / "manual.pdf"

    csv_file.write_text(
        "Modbus;Inverter;SMA;Sunny_Tripower_X Generic;;;;;;;\r\n"
        "1;3;30775;I32;;Puissance;P_AC;1.000000;0.000000;W;4\r\n",
        encoding="utf-8",
    )
    ini_file.write_text(
        "Modbus_VariablesTables={\r\n1;1;Puissance;5;1;1;;;1;0;W;4\r\n}\r\n",
        encoding="utf-8",
    )
    src_file.write_bytes(b"%PDF-1.4 dummy")

    m1 = update_range_versions(rng_dir)
    versions_path = rng_dir / "VERSIONS.json"
    assert versions_path.is_file()
    assert m1["files"]["WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv"]["version"] == "1.0.0"
    assert m1["files"]["WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv"]["register_count"] == 1
    assert m1["files"]["WebdynSun/INV_SMA_Sunny_Tripower_X_Generic.ini"]["version"] == "1.0.0"
    assert m1["files"]["WebdynSun/INV_SMA_Sunny_Tripower_X_Generic.ini"]["register_count"] == 1

    raw_before = versions_path.read_text(encoding="utf-8")
    m2 = update_range_versions(rng_dir)
    assert versions_path.read_text(encoding="utf-8") == raw_before
    assert m2["files"]["WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv"]["version"] == "1.0.0"

    # Modify CSV content -> version must bump to 1.0.1 and keep history of length 2
    csv_file.write_text(
        "Modbus;Inverter;SMA;Sunny_Tripower_X Generic;;;;;;;\r\n"
        "1;3;30775;I32;;Puissance;P_AC;1.000000;0.000000;W;4\r\n"
        "2;3;30803;U32;;Frequence;FREQ;0.010000;0.000000;Hz;4\r\n",
        encoding="utf-8",
    )
    m3 = update_range_versions(rng_dir)
    csv_meta = m3["files"]["WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv"]
    assert csv_meta["version"] == "1.0.1"
    assert csv_meta["register_count"] == 2
    assert len(csv_meta["history"]) == 2
    assert m3["files"]["WebdynSun/INV_SMA_Sunny_Tripower_X_Generic.ini"]["version"] == "1.0.0"

    loaded = json.loads(versions_path.read_text(encoding="utf-8"))
    assert loaded["manufacturer"] == "SMA"
    assert loaded["range"] == "Sunny_Tripower_X"


def test_dynamic_versioning_on_future_equipment_generation(tmp_path: Path) -> None:
    """Verify future equipment generated via Generator + webdynsun_ini + consolidator auto-versions."""
    from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
    from DefFileGenerator.range_consolidator import consolidate_directory
    from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

    root = tmp_path / "catalog"
    wpm_dir = root / "FutureVendor" / "FutureSeries" / "WebdynSunPM"
    wsun_dir = root / "FutureVendor" / "FutureSeries" / "WebdynSun"
    wpm_dir.mkdir(parents=True, exist_ok=True)
    wsun_dir.mkdir(parents=True, exist_ok=True)

    csv_out = wpm_dir / "INV_FutureVendor_FutureSeries_Generic.csv"
    ini_out = wsun_dir / "INV_FutureVendor_FutureSeries_Generic.ini"

    gen = Generator()
    rows = [
        {
            "Info1": "3",
            "Info2": "40001",
            "Info3": "U16",
            "Info4": "",
            "Name": "Active Power",
            "Tag": "P_AC",
            "CoefA": "1.000000",
            "CoefB": "0.000000",
            "Unit": "W",
            "Action": "4",
        }
    ]
    cfg = CSVHeaderConfig(
        manufacturer="FutureVendor",
        model="FutureSeries Generic",
        protocol="Modbus",
        category="Inverter",
    )
    assert gen.write_output_csv(str(csv_out), rows, cfg)
    ok_ini, _ = convert_sunpm_csv_to_webdynsun_ini(csv_out, ini_out)
    assert ok_ini

    versions_file = root / "FutureVendor" / "FutureSeries" / "VERSIONS.json"
    assert versions_file.is_file()
    assert not (root / "FutureVendor" / "FutureSeries" / "sources").exists()
    vdata = json.loads(versions_file.read_text(encoding="utf-8"))
    assert "WebdynSunPM/INV_FutureVendor_FutureSeries_Generic.csv" in vdata["files"]
    assert "WebdynSun/INV_FutureVendor_FutureSeries_Generic.ini" in vdata["files"]
    assert (
        vdata["files"]["WebdynSunPM/INV_FutureVendor_FutureSeries_Generic.csv"]["version"]
        == "1.0.0"
    )

    # Consolidator preserves/updates versioning dynamically
    consolidate_directory(root, generate_ini=True)
    assert versions_file.is_file()
    assert not (root / "FutureVendor" / "FutureSeries" / "sources").exists()


def test_consolidation_preserves_published_legacy_model_pairs(tmp_path: Path) -> None:
    from DefFileGenerator.io_utils import find_definition_file
    from DefFileGenerator.range_consolidator import (
        consolidate_directory,
        resolve_consolidated_source,
    )
    from DefFileGenerator.versioning import sync_versioning_for_range
    from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

    root = tmp_path / "production"
    manufacturer = root / "SMA"
    generic = (
        manufacturer / "Sunny_Tripower_X" / "WebdynSunPM" / "INV_SMA_Sunny_Tripower_X_Generic.csv"
    )
    model_names = ("INV_SMA_STP_X.csv", "INV_SMA_SunnyTripower_X.csv")
    legacy_csvs = [
        manufacturer / f"Legacy_{Path(name).stem}" / "WebdynSunPM" / name for name in model_names
    ]
    for path in (generic, *legacy_csvs):
        path.parent.mkdir(parents=True)
        path.write_text(
            "Modbus;Inverter;SMA;Sunny_Tripower_X;;;;;;;\n"
            "1;3;30775;I32;;Active power;P_AC;1.000000;0.000000;W;4\n",
            encoding="utf-8",
            newline="\r\n",
        )
        range_dir = path.parent.parent
        ini_path = range_dir / "WebdynSun" / path.with_suffix(".ini").name
        ini_path.parent.mkdir()
        assert convert_sunpm_csv_to_webdynsun_ini(path, ini_path)[0]
        sync_versioning_for_range(range_dir)

    artifacts = {
        path: path.read_bytes()
        for csv_path in legacy_csvs
        for path in csv_path.parent.parent.rglob("*")
        if path.is_file()
    }

    for _ in range(2):
        stats = consolidate_directory(root)
        assert stats["ranges"] == stats["output_csvs"] == stats["ini_valid"] == 3
        assert {path: path.read_bytes() for path in artifacts} == artifacts
        for legacy_path in legacy_csvs:
            assert find_definition_file(root, legacy_path.name) == legacy_path
            assert resolve_consolidated_source(tmp_path, legacy_path.name) == generic


def test_consolidation_reserves_legacy_range_paths(tmp_path: Path) -> None:
    from DefFileGenerator.range_consolidator import consolidate_directory

    legacy = tmp_path / "Generic" / "Legacy_Exact"
    ini = legacy / "WebdynSun/old.ini"
    ini.parent.mkdir(parents=True)
    ini_bytes = b"Historical WebdynSun file"
    ini.write_bytes(ini_bytes)
    notes = tmp_path / "Vendor/Legacy_Notes/sources/NOTES.md"
    notes.parent.mkdir(parents=True)
    notes.write_text("Historical source notes", encoding="utf-8")
    (tmp_path / "INV_Vendor_Legacy_Exact.csv").write_bytes(
        b"Modbus;Inverter;Vendor;Legacy Exact;;;;;;;\r\n"
        b"1;3;100;U16;;Power;P_AC;1.000000;0.000000;W;4\r\n"
    )

    for _ in range(2):
        result = consolidate_directory(tmp_path, generate_ini=False)
        assert result["output_csvs"] == 1
        assert ini.read_bytes() == ini_bytes
        assert notes.read_text(encoding="utf-8") == "Historical source notes"
        assert not (legacy / "WebdynSunPM").exists()
        assert len(list((tmp_path / "Generic").glob("Legacy-Exact/WebdynSunPM/*.csv"))) == 1


def test_versioning_edge_cases_bom_corrupt_history_and_missing_dir(tmp_path: Path) -> None:
    """Verify versioning resists missing directories, UTF-8 BOM, and corrupted history fields."""
    from DefFileGenerator.range_consolidator import collapse_exact_duplicate_ranges

    missing = tmp_path / "DoesNotExist" / "Range"
    res = update_range_versions(missing)
    assert res["files"] == {}
    assert not missing.exists()
    assert collapse_exact_duplicate_ranges(tmp_path / "Nope") == 0

    rng_dir = tmp_path / "Vendor" / "RangeA"
    wpm_dir = rng_dir / "WebdynSunPM"
    wpm_dir.mkdir(parents=True, exist_ok=True)
    csv_f = wpm_dir / "INV_Vendor_RangeA_Generic.csv"
    csv_f.write_text(
        "Modbus;Inverter;Vendor;RangeA Generic;;;;;;;\r\n"
        "1;3;100;U16;;Power;P_AC;1.000000;0.000000;W;4\r\n",
        encoding="utf-8",
    )
    # Write a VERSIONS.json with UTF-8 BOM and corrupted non-list history
    (rng_dir / "VERSIONS.json").write_bytes(
        b"\xef\xbb\xbf"
        + json.dumps(
            {
                "files": {
                    "WebdynSunPM/INV_Vendor_RangeA_Generic.csv": {
                        "version": "1.0.0",
                        "sha256": "deadbeef",
                        "history": "corrupted-string",
                    }
                }
            }
        ).encode("utf-8")
    )
    updated = update_range_versions(rng_dir)
    meta = updated["files"]["WebdynSunPM/INV_Vendor_RangeA_Generic.csv"]
    assert meta["version"] == "1.0.1"
    assert isinstance(meta["history"], list) and len(meta["history"]) == 1


def test_generate_catalog_readme_exact_counts(tmp_path: Path) -> None:
    """Verify catalog-level README generator emits exact CSV, INI, and prefix counts."""
    from DefFileGenerator.versioning import generate_catalog_readme

    cat = tmp_path / "production"
    wpm = cat / "Acme" / "Pro" / "WebdynSunPM"
    wsun = cat / "Acme" / "Pro" / "WebdynSun"
    wpm.mkdir(parents=True, exist_ok=True)
    wsun.mkdir(parents=True, exist_ok=True)
    (wpm / "INV_Acme_Pro_Generic.csv").write_text(
        "Modbus;Inverter;Acme;Pro Generic;;;;;;;\r\n"
        "1;3;100;U16;;Power;P_AC;1.000000;0.000000;W;4\r\n",
        encoding="utf-8",
    )
    (wsun / "INV_Acme_Pro_Generic.ini").write_text(
        "Modbus_VariablesTables={\r\n}\r\n", encoding="utf-8"
    )
    rm = generate_catalog_readme(cat, title="Production Catalog")
    txt = rm.read_text(encoding="utf-8")
    assert "**1 definition files**" in txt
    assert "**1 `.ini` companions**" in txt
    assert "`INV_`" in txt
    assert "[`Acme`](./Acme/)" in txt


def test_notes_md_injected_into_sources_readme_and_excluded_from_binaries(tmp_path: Path) -> None:
    """Verify optional sources/NOTES.md enriches sources/README.md without polluting VERSIONS.json."""
    from DefFileGenerator.versioning import sync_versioning_for_range

    rng_dir = tmp_path / "KippZonen" / "SMP10"
    wpm = rng_dir / "WebdynSunPM"
    wsun = rng_dir / "WebdynSun"
    src = rng_dir / "sources"
    for d in (wpm, wsun, src):
        d.mkdir(parents=True, exist_ok=True)
    (wpm / "SEN_KippZonen_SMP10_Generic.csv").write_text(
        "Modbus;Sensor;KippZonen;SMP10 Generic;;;;;;;\r\n"
        "1;4;8;I16;;IO_BODY_TEMPERATURE;TEMP_INT;0.100000;0.000000;degC;4\r\n",
        encoding="utf-8",
    )
    (wsun / "SEN_KippZonen_SMP10_Generic.ini").write_text(
        "Modbus_VariablesTables={\r\n}\r\n", encoding="utf-8"
    )
    (src / "manual.pdf").write_bytes(b"%PDF-1.4 sample")
    (src / "NOTES.md").write_text("## Technical Notes\n- 19200 baud 8E1", encoding="utf-8")

    manifest = sync_versioning_for_range(rng_dir, update_readme=True)
    assert [s["filename"] for s in manifest["sources"]] == ["manual.pdf"]
    readme_txt = (src / "README.md").read_text(encoding="utf-8")
    assert "## Technical Notes" in readme_txt
    assert "19200 baud 8E1" in readme_txt


def test_update_range_versions_concurrent_calls_preserve_history(tmp_path: Path) -> None:
    """Concurrent update_range_versions calls on one range never clobber version history."""
    from concurrent.futures import ThreadPoolExecutor

    rng_dir = tmp_path / "Acme" / "Concurrent"
    wpm = rng_dir / "WebdynSunPM"
    wsun = rng_dir / "WebdynSun"
    wpm.mkdir(parents=True, exist_ok=True)
    wsun.mkdir(parents=True, exist_ok=True)
    (wpm / "INV_Acme_Concurrent_Generic.csv").write_text(
        "Modbus;Inverter;Acme;Concurrent Generic;;;;;;;\r\n"
        "1;3;100;U16;;Power;P_AC;1.000000;0.000000;W;4\r\n",
        encoding="utf-8",
    )
    (wsun / "INV_Acme_Concurrent_Generic.ini").write_text(
        "Modbus_VariablesTables={\r\n}\r\n", encoding="utf-8"
    )

    with ThreadPoolExecutor(max_workers=4) as pool:
        results = list(pool.map(lambda _: update_range_versions(rng_dir), range(8)))

    assert len(results) == 8
    final = json.loads((rng_dir / "VERSIONS.json").read_text(encoding="utf-8"))
    assert "WebdynSunPM/INV_Acme_Concurrent_Generic.csv" in final["files"]
    assert "WebdynSun/INV_Acme_Concurrent_Generic.ini" in final["files"]


def test_update_range_versions_16_thread_stress(tmp_path):
    from concurrent.futures import ThreadPoolExecutor

    rng_dir = tmp_path / "Acme" / "Stress16"
    pm_dir = rng_dir / "WebdynSunPM"
    ini_dir = rng_dir / "WebdynSun"
    pm_dir.mkdir(parents=True)
    ini_dir.mkdir(parents=True)
    (pm_dir / "INV_Acme_Stress16_Generic.csv").write_text(
        "Modbus;Inverter;Acme;Stress16;;;;;;;\r\n1;3;0;U16;;P;P_AC;1.0;0.0;W;4\r\n",
        encoding="utf-8",
    )
    (ini_dir / "INV_Acme_Stress16_Generic.ini").write_text(
        "Modbus_RequestsTables={\r\n1;R1;3;0;0;1;1;2;0;0\r\n}\r\nModbus_VariablesTables={\r\n}\r\n",
        encoding="utf-8",
    )

    with ThreadPoolExecutor(max_workers=16) as pool:
        results = list(pool.map(lambda _: update_range_versions(rng_dir), range(16)))
    assert len(results) == 16
    final = json.loads((rng_dir / "VERSIONS.json").read_text(encoding="utf-8"))
    assert "WebdynSunPM/INV_Acme_Stress16_Generic.csv" in final["files"]
