"""Targeted regression and optimization tests for Stream 1 (opt-core)."""

from __future__ import annotations

import logging
import subprocess
import sys
from pathlib import Path

import pytest

from DefFileGenerator._version import __version__
from DefFileGenerator.batch_parser import BatchModbusParser
from DefFileGenerator.def_gen import Generator
from DefFileGenerator.knowledge_miner import train_knowledge_from_definitions
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.report_generator import analyze_definitions_directory
from DefFileGenerator.version_manager import DefinitionVersionControl


def _write_valid_definition_csv(
    path: Path,
    *,
    manufacturer: str = "TestMfg",
    model: str = "TestModel",
    rows: list[str] | None = None,
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    header = f"Modbus;Inverter;{manufacturer};{model};;;;;;;\r\n"
    body = rows or [
        "1;3;40001;U16;;Active Power;P_AC;1.0;0.0;W;4\r\n",
        "2;3;40002;U16;;Grid Frequency;FREQ;0.01;0.0;Hz;4\r\n",
    ]
    path.write_bytes((header + "".join(body)).encode("utf-8"))


def test_cli_version_has_no_runtime_warning() -> None:
    """Running python -W error::RuntimeWarning -m DefFileGenerator.main --version must exit 0."""
    res = subprocess.run(
        [
            sys.executable,
            "-W",
            "error::RuntimeWarning",
            "-m",
            "DefFileGenerator.main",
            "--version",
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert res.returncode == 0, f"stderr: {res.stderr}\nstdout: {res.stdout}"
    assert f"deffilegen {__version__}" in res.stdout


def test_importing_package_does_not_eagerly_import_main() -> None:
    """import DefFileGenerator must not load DefFileGenerator.main into sys.modules."""
    code = (
        "import sys, DefFileGenerator; "
        "assert 'DefFileGenerator.main' not in sys.modules, "
        "'DefFileGenerator.main was eagerly imported'"
    )
    res = subprocess.run(
        [sys.executable, "-c", code],
        capture_output=True,
        text=True,
        check=False,
    )
    assert res.returncode == 0, f"stderr: {res.stderr}\nstdout: {res.stdout}"


def test_batch_modbus_parser_serial_vs_workers_parity(tmp_path: Path) -> None:
    """Serial (workers=1) and multi-worker (workers=2) runs must produce identical summaries."""
    in_dir = tmp_path / "inputs"
    in_dir.mkdir()

    (in_dir / "Huawei_SUN2000.csv").write_text(
        "Address,Name,Type,Unit\n40001,Grid Voltage L1,U16,V\n40002,Grid Current L1,U16,A\n",
        encoding="utf-8",
    )
    (in_dir / "SMA_STP.json").write_text(
        '[{"Address": "100", "Name": "Active Power", "Type": "U32", "Unit": "W"}]',
        encoding="utf-8",
    )
    (in_dir / "Broken_Doc.pdf").write_bytes(b"%PDF-1.4\nCORRUPT\n")

    out_serial = tmp_path / "out_serial"
    out_parallel = tmp_path / "out_parallel"

    summary_serial = BatchModbusParser(force=True, workers=1).process_directory(in_dir, out_serial)
    summary_parallel = BatchModbusParser(force=True, workers=2).process_directory(
        in_dir, out_parallel
    )

    for key in ("total_files", "processed", "successes", "failures", "skipped"):
        assert summary_serial[key] == summary_parallel[key]

    assert summary_serial["total_files"] == 3
    assert summary_serial["successes"] == 2
    assert summary_serial["failures"] == 1

    serial_files = sorted(summary_serial["files"], key=lambda item: item["name"])
    parallel_files = sorted(summary_parallel["files"], key=lambda item: item["name"])
    assert [f["name"] for f in serial_files] == [f["name"] for f in parallel_files]
    assert [f["status"] for f in serial_files] == [f["status"] for f in parallel_files]

    serial_csvs = {p.name: p.read_bytes() for p in out_serial.glob("*.csv")}
    parallel_csvs = {p.name: p.read_bytes() for p in out_parallel.glob("*.csv")}
    assert serial_csvs == parallel_csvs


def test_sources_pruning_across_report_version_and_knowledge(tmp_path: Path) -> None:
    """report_generator, version_manager, and knowledge_miner must skip sources/ subdirectories."""
    root = tmp_path / "defs"
    prod_csv = root / "VendorA" / "Range1" / "INV_VendorA_Model1.csv"
    _write_valid_definition_csv(prod_csv, manufacturer="VendorA", model="Model1")

    # Vendor raw CSV inside sources/ must never be treated as a definition file
    source_csv = root / "VendorA" / "Range1" / "sources" / "raw_vendor_table.csv"
    _write_valid_definition_csv(
        source_csv,
        manufacturer="SourceNoise",
        model="NoiseModel",
        rows=["1;3;50000;U16;;UniqueNoiseVar;NOISE_ONLY_TAG;1.0;0.0;W;4\r\n"],
    )

    # 1. report_generator.analyze_definitions_directory
    stats = analyze_definitions_directory(root)
    assert stats.total_files == 1
    assert [f.filename for f in stats.file_stats] == ["INV_VendorA_Model1.csv"]

    # 2. version_manager.DefinitionVersionControl.commit
    dvc = DefinitionVersionControl(repo_root=tmp_path, store_dir=tmp_path / "store")
    commit = dvc.commit(root, "Prune sources check")
    assert commit.files_count == 1
    assert list(commit.manifest.keys()) == ["INV_VendorA_Model1.csv"]

    # 3. knowledge_miner.train_knowledge_from_definitions
    knowledge = train_knowledge_from_definitions(
        directories=root,
        force_retrain=True,
        auto_activate=False,
    )
    assert knowledge.total_definitions_mined == 1
    assert knowledge.get_learned_tag("UniqueNoiseVar") == ""


def test_verify_file_pillars_with_and_without_generator(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    """verify_file_pillars produces identical results with default or explicit Generator."""
    valid_csv = tmp_path / "INV_TestMfg_ModelA.csv"
    _write_valid_definition_csv(valid_csv)

    overlap_csv = tmp_path / "INV_TestMfg_ModelOverlap.csv"
    _write_valid_definition_csv(
        overlap_csv,
        rows=[
            "1;3;40001;U32;;Power 32bit;P_AC;1.0;0.0;W;4\r\n",
            "2;3;40002;U16;;Voltage 16bit;U_AC;1.0;0.0;V;4\r\n",
        ],
    )

    invalid_csv = tmp_path / "bad_name.csv"
    invalid_csv.write_bytes(
        b"\xef\xbb\xbfmodbusRTU;Inverter;Test;Model;;;;;;;\n1;9;40001;BADTYPE;;X;dup;nan;0;W;99\n"
    )

    explicit_gen = Generator()
    with caplog.at_level(logging.WARNING):
        for candidate in (valid_csv, overlap_csv, invalid_csv):
            res_default = verify_file_pillars(candidate, strict_crlf=True)
            res_explicit = verify_file_pillars(candidate, strict_crlf=True, generator=explicit_gen)
            assert res_default == res_explicit

    assert not any("Address overlap detected" in rec.message for rec in caplog.records)
