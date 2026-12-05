"""Regression and adversarial test suite for v9.0 audit remediations.

Covers packaging invariants, Web UI/API security & contract fixes, CAS version control
traversal & atomicity guards, Discovery/SunSpec/INI/Core boundary hardening, CLI exit codes,
consolidator bit-overlap & merge safety, report honesty, and GUI workbook archive bounds.
"""

from __future__ import annotations

import csv
import io
import json
import os
import sys
import tomllib
import zipfile
from pathlib import Path
from typing import Any
from unittest.mock import AsyncMock, patch

import pytest
from fastapi.testclient import TestClient

import web.app as web_app
from DefFileGenerator.batch_parser import BatchModbusParser
from DefFileGenerator.def_gen import ALLOWED_ACTIONS, GeneratorConfig, run_generator
from DefFileGenerator.discovery.document_extractor import DocumentExtractor, ExtractedTable
from DefFileGenerator.discovery.models import (
    IdentityCandidate,
    ValidationStatus,
)
from DefFileGenerator.discovery.orchestrator import AutonomousPipelineResult
from DefFileGenerator.discovery.register_normalizer import RegisterNormalizer
from DefFileGenerator.gui import _inspect_excel_sheets
from DefFileGenerator.main import main as cli_main
from DefFileGenerator.range_consolidator import (
    _normalize_row,
    _occupied_slots,
    consolidate_directory,
)
from DefFileGenerator.report_generator import (
    analyze_definitions_directory,
    generate_directory_technical_report,
)
from DefFileGenerator.sunspec import (
    SunSpecDefinitionGenerator,
    SunSpecGenerationTarget,
    SunSpecProfileGeneration,
    SunSpecTopology,
)
from DefFileGenerator.version_manager import DefinitionVersionControl
from DefFileGenerator.versioning import generate_catalog_readme
from DefFileGenerator.webdynsun_ini import render_webdynsun_ini_from_rows
from web.app import app

REPO_ROOT = Path(__file__).resolve().parents[2]


# ---------------------------------------------------------------------------
# 1. Packaging, Spec & Script Path Invariants
# ---------------------------------------------------------------------------


def test_pyproject_bundles_dataset_knowledge_and_targets_py311() -> None:
    data = tomllib.loads((REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    pkg_data = data["tool"]["setuptools"]["package-data"]
    assert "dataset_knowledge.json" in pkg_data.get("DefFileGenerator", [])
    assert "static/*" in pkg_data.get("web", [])
    assert data["tool"]["mypy"]["python_version"] == "3.11"


def test_pyinstaller_spec_includes_web_modules_for_cli() -> None:
    spec_text = (REPO_ROOT / "DefFileGenerator.spec").read_text(encoding="utf-8")
    assert '"web"' in spec_text
    assert '"web.app"' in spec_text


def test_moved_generator_scripts_resolve_repo_root_correctly() -> None:
    for rel in ("scripts/generate_dyness_definitions.py", "scripts/generate_mars_definitions.py"):
        text = (REPO_ROOT / rel).read_text(encoding="utf-8")
        assert (
            "Path(__file__).resolve().parent.parent" in text
            or "Path(__file__).resolve().parents[1]" in text
        )


# ---------------------------------------------------------------------------
# 2. Web API Contract & Security Regressions
# ---------------------------------------------------------------------------


def test_web_audit_preserves_canonical_filename_for_pillar_1() -> None:
    client = TestClient(app)
    valid_csv = (
        "Modbus;Inverter;TestVendor;Model1;;;;;;;\r\n"
        "1;3;40001;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n"
    )
    res = client.post(
        "/api/audit",
        files={"file": ("INV_TestVendor_Model1.csv", valid_csv.encode("utf-8"), "text/csv")},
        data={"strict_overlap": "true", "auto_fix": "false"},
    )
    assert res.status_code == 200
    body = res.json()
    assert body["pillars_valid"] is True, f"Unexpected Pillar 1 failure: {body['pillar_issues']}"
    assert body["pillar_issues"] == []


def test_web_audit_autofix_exception_returns_400() -> None:
    client = TestClient(app)
    csv_bytes = b"Modbus;Inverter;TestVendor;M1;;;;;;;\r\n1;3;100;U16;;Power;P_AC;1;0;W;4\r\n"
    with patch(
        "DefFileGenerator.knowledge_miner.auto_fix_definition_file",
        side_effect=RuntimeError("corrupt file"),
    ):
        res = client.post(
            "/api/audit",
            files={"file": ("INV_TestVendor_M1.csv", csv_bytes, "text/csv")},
            data={"auto_fix": "true"},
        )
    assert res.status_code == 400


def test_web_discovery_upload_respects_enable_ocr_false() -> None:
    client = TestClient(app)
    mock_result = AutonomousPipelineResult(
        success=False, status=ValidationStatus.NOT_FOUND, query="Test"
    )
    with patch(
        "DefFileGenerator.discovery.orchestrator.WorkflowOrchestrator.run",
        new_callable=AsyncMock,
        return_value=mock_result,
    ) as mock_run:
        res = client.post(
            "/api/discovery/upload",
            files={"file": ("sample.csv", b"Address,Name,Type\n100,Power,U16\n", "text/csv")},
            data={"query": "Huawei SUN2000", "enable_ocr": "false"},
        )
    assert res.status_code == 200
    assert mock_run.await_args is not None
    assert mock_run.await_args.kwargs["enable_ocr"] is False
    assert mock_run.await_args.kwargs["query"] == "Huawei SUN2000"


def test_web_revalidate_rejects_oversized_registers_and_illegal_filename() -> None:
    client = TestClient(app)
    bad_name_payload: dict[str, Any] = {
        "filename": "INV_Bad:Name*.csv",
        "protocol": "Modbus",
        "category": "Inverter",
        "manufacturer": "Mfg",
        "model": "Mod",
        "registers": [
            {
                "index": 1,
                "reg_type": "3",
                "address": 100,
                "data_type": "U16",
                "name": "Power",
                "tag": "P_AC",
                "factor": 1.0,
                "offset": 0.0,
                "unit": "W",
                "action": "4",
            }
        ],
    }
    res_bad = client.post("/api/definition/revalidate", json=bad_name_payload)
    assert res_bad.status_code == 400

    with patch.object(web_app, "MAX_WEB_REGISTERS", 1):
        too_many = dict(bad_name_payload)
        too_many["filename"] = "INV_Valid_Mod.csv"
        too_many["registers"] = bad_name_payload["registers"] * 2
        res_limit = client.post("/api/definition/revalidate", json=too_many)
    assert res_limit.status_code == 400


def test_web_pillars_honestly_flags_non_utf8_and_index_mismatch() -> None:
    client = TestClient(app)
    # Non-UTF-8 bytes must fail encoding_schema
    res_utf8 = client.post(
        "/api/pillars",
        files={"file": ("INV_Test_Model.csv", b"\xff\xfeinvalid", "text/csv")},
    )
    assert res_utf8.status_code == 200
    body_utf8 = res_utf8.json()
    assert body_utf8["is_valid"] is False
    assert body_utf8["pillars"]["encoding_schema"] is False

    # Sequential index mismatch must fail encoding_schema (never all-green when invalid)
    bad_idx = (
        "Modbus;Inverter;Test;Model;;;;;;;\r\n"
        "5;3;40001;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n"
    )
    res_idx = client.post(
        "/api/pillars",
        files={"file": ("INV_Test_Model.csv", bad_idx.encode("utf-8"), "text/csv")},
    )
    assert res_idx.status_code == 200
    body_idx = res_idx.json()
    assert body_idx["is_valid"] is False
    assert any(not v for v in body_idx["pillars"].values())


@pytest.mark.parametrize(
    "overrides",
    [
        {"base_address": -1},
        {"base_address": 70000},
        {"common_model_len": 99},
        {"mppt_ports": 200},
        {"model_ids": [1, 103, 701]},
    ],
)
def test_web_sunspec_generate_bounds_validation(overrides: dict) -> None:
    client = TestClient(app)
    payload = {
        "manufacturer": "TestMfg",
        "model": "TestModel",
        "category": "Inverter",
        "base_address": 40000,
        "common_model_len": 65,
        "profile": "Legacy",
        "topology": "ThreePhase",
        "model_ids": [1, 103],
        "mppt_ports": 0,
    }
    payload.update(overrides)
    res = client.post("/api/sunspec/generate", json=payload)
    assert res.status_code == 400


def test_web_limit_zero_and_negative_return_empty_lists() -> None:
    client = TestClient(app)
    for url in (
        "/api/audit-trail?limit=0",
        "/api/audit-trail?limit=-5",
        "/api/versions?limit=0",
        "/api/versions?limit=-5",
    ):
        res = client.get(url)
        assert res.status_code == 200
        assert res.json() == []


def test_web_library_lookup_prunes_sources_directories(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(web_app, "__file__", str(tmp_path / "web" / "app.py"))
    src_csv = tmp_path / "production" / "Vendor" / "Range" / "sources" / "INV_Hidden_Source.csv"
    src_csv.parent.mkdir(parents=True)
    src_csv.write_text("Modbus;Inverter;Vendor;Range;;;;;;;\r\n", encoding="utf-8")
    (tmp_path / "Definitions").mkdir(parents=True)

    client = TestClient(app)
    res = client.get("/api/library/INV_Hidden_Source.csv")
    assert res.status_code == 404


# ---------------------------------------------------------------------------
# 3. CAS Version Control Security & Atomicity
# ---------------------------------------------------------------------------


def test_cas_blocks_traversal_and_invalid_tags_and_limits(tmp_path: Path) -> None:
    store = tmp_path / "store"
    work = tmp_path / "work"
    work.mkdir()
    vc = DefinitionVersionControl(repo_root=tmp_path, store_dir=store)

    # Traversal in commit_id and sha256 must raise ValueError
    with pytest.raises(ValueError):
        vc.get_commit("../../outside")
    with pytest.raises(ValueError):
        vc._read_blob("../../../../etc/passwd")
    with pytest.raises(ValueError):
        vc._read_blob("not-a-valid-sha256")

    # Invalid tag in commit() must fail BEFORE mutating HEAD
    (work / "INV_A_B.csv").write_text(
        "Modbus;Inverter;A;B;;;;;;;\r\n1;3;100;U16;;Power;P_AC;1;0;W;4\r\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError):
        vc.commit(work, message="bad tag", tags=["good-tag", "bad/tag"])
    assert vc.get_head() is None

    # Valid commit, then test invalid tag edge cases and limit <= 0
    c1 = vc.commit(work, message="ok")
    assert vc.log(limit=0) == []
    assert vc.log(limit=-1) == []
    with pytest.raises(ValueError):
        vc.create_tag(".", c1.commit_id)
    with pytest.raises(ValueError):
        vc.create_tag("v1\n", c1.commit_id)

    # Dry-run restore must NOT create a missing target directory
    dry_target = tmp_path / "should_not_exist"
    restored = vc.restore(c1.commit_id, dry_target, dry_run=True)
    assert len(restored) == 1
    assert not dry_target.exists()

    # Corrupt blob detection before writing anything to target_dir
    blob_sha = c1.manifest["INV_A_B.csv"].sha256
    blob_path = vc.blobs_dir / blob_sha[:2] / blob_sha[2:]
    blob_path.write_bytes(b"TAMPERED")
    restore_target = tmp_path / "restore_atomic"
    with pytest.raises(ValueError, match="corruption"):
        vc.restore(c1.commit_id, restore_target, dry_run=False)
    assert not restore_target.exists()


def test_cas_diff_distinguishes_same_address_across_function_codes(tmp_path: Path) -> None:
    vc = DefinitionVersionControl(repo_root=tmp_path, store_dir=tmp_path / "store")
    old_csv = (
        "Modbus;Inverter;A;B;;;;;;;\r\n"
        "1;3;100;U16;;HoldingPower;P_AC;1.0;0.0;W;4\r\n"
        "2;4;100;U16;;InputVoltage;U_AC;0.1;0.0;V;4\r\n"
    )
    new_csv = (
        "Modbus;Inverter;A;B;;;;;;;\r\n"
        "1;3;100;U32;;HoldingPower;P_AC;1.0;0.0;W;4\r\n"
        "2;4;100;U16;;InputVoltage;U_AC;0.1;0.0;V;4\r\n"
    )
    diff = vc._compare_definition_csv(old_csv, new_csv)
    assert diff["modified_registers_count"] == 1
    assert diff["modified_registers"][0]["fc"] == "3"
    assert diff["modified_registers"][0]["address"] == "100"


# ---------------------------------------------------------------------------
# 4. Discovery, SunSpec, INI, Core, Consolidator, Report, CLI & GUI Hardening
# ---------------------------------------------------------------------------


def test_discovery_extractor_rejects_oversized_excel_zip_bomb() -> None:
    # Build a valid small xlsx zip and patch archive member size limit
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/worksheets/sheet1.xml", "x" * 2048)
    extractor = DocumentExtractor()
    with patch("DefFileGenerator.extractor.MAX_EXCEL_ARCHIVE_MEMBER_BYTES", 512):
        tables = extractor._extract_xlsx(buf.getvalue())
    assert tables == []


def test_discovery_normalizer_deduplicates_unique_sunpm_tags_and_uses_model_dump() -> None:
    normalizer = RegisterNormalizer()
    identity = IdentityCandidate(
        manufacturer="Huawei",
        model_family="SUN2000",
        exact_model="SUN2000-100KTL",
        confidence_score=1.0,
    )
    tables = [
        ExtractedTable(
            source_format="csv",
            headers=["Misc1", "Misc2"],
            rows=[["foo", "bar"]],
        ),
        ExtractedTable(
            source_format="csv",
            headers=["PDU Address", "Name", "Type", "Multiplier", "Unit"],
            rows=[
                ["32080", "Active Power", "I32", "1", "W"],
                ["32082", "Active Power", "I32", "1", "W"],
            ],
        ),
    ]
    model = normalizer.normalize(tables, identity)
    assert len(model.unresolved_rows) == 1
    p_ac_tags = [r.canonical_sunpm_tag for r in model.registers if r.canonical_sunpm_tag == "P_AC"]
    assert len(p_ac_tags) == 1


def test_sunspec_small_fixed_scale_factor_does_not_round_to_zero(tmp_path: Path) -> None:
    from DefFileGenerator.sunspec.pics_parser import PICSDocument

    pics = PICSDocument()
    pics.fixed_scale_factors[(103, "W_SF")] = -7
    target = SunSpecGenerationTarget(
        prefix="INV",
        manufacturer="TestMfg",
        model_name="PrecisionTest",
        profile=SunSpecProfileGeneration.LEGACY,
        topology=SunSpecTopology.THREE_PHASE,
        model_ids=[1, 103],
        base_address=40000,
    )
    gen = SunSpecDefinitionGenerator()
    res = gen.generate(target, output_dir=tmp_path, pics_doc=pics, force_overwrite=True)
    content = res.output_path.read_text(encoding="utf-8")
    assert ";0.0000001;" in content


def test_webdynsun_ini_neutralizes_newline_injection_in_skipped_notes() -> None:
    rows = [
        ["1", "3", "bad\nINJECTED_DIRECTIVE=1", "U16", "", "Bad", "", "1", "0", "", "4"],
        ["2", "3", "100", "U16", "", "Power", "P_AC", "1", "0", "W", "4"],
    ]
    content, skipped = render_webdynsun_ini_from_rows(rows)
    assert len(skipped) == 1
    for line in content.splitlines():
        assert not line.startswith("INJECTED_DIRECTIVE")


def test_def_gen_allows_action_10_and_forwards_encoding(tmp_path: Path) -> None:
    assert "10" in ALLOWED_ACTIONS
    assert BatchModbusParser().protocol == "Modbus"

    out_csv = tmp_path / "INV_Enc_Test.csv"
    cfg = GeneratorConfig(
        output=str(out_csv),
        manufacturer="EncMfg",
        model="EncMod",
        protocol="Modbus",
        category="Inverter",
        encoding="utf-16",
    )
    ok = run_generator(
        cfg,
        input_data=[
            {
                "Info1": "3",
                "Info2": "100",
                "Info3": "U16",
                "Info4": "",
                "Name": "Active Power",
                "Tag": "P_AC",
                "CoefA": "1.0",
                "CoefB": "0.0",
                "Unit": "W",
                "Action": "10",
            }
        ],
    )
    assert ok is True
    raw = out_csv.read_bytes()
    assert raw.startswith((b"\xff\xfe", b"\xfe\xff"))


def test_generate_webdyn_def_help_and_report_flag_without_pollution(tmp_path: Path) -> None:
    import generate_webdyn_def

    orig_cwd = os.getcwd()
    try:
        os.chdir(tmp_path)
        with patch.object(sys, "argv", ["generate_webdyn_def.py", "--help"]):
            with pytest.raises(SystemExit) as exc:
                generate_webdyn_def.main()
            assert exc.value.code == 0
        # Zero files polluted in CWD
        assert list(tmp_path.iterdir()) == []

        # Passing --report directly after model must NOT overwrite category with report path
        src = tmp_path / "in.csv"
        src.write_text("Register,Name,Data Type,Unit\n40001,Power,uint16,W\n", encoding="utf-8")
        out = tmp_path / "out.csv"
        rep = tmp_path / "rep.md"
        with patch.object(
            sys,
            "argv",
            ["generate_webdyn_def.py", str(src), str(out), "Mfg", "Mod", "--report", str(rep)],
        ):
            with pytest.raises(SystemExit) as exc:
                generate_webdyn_def.main()
            assert exc.value.code == 0
        header = out.read_text(encoding="utf-8").splitlines()[0]
        assert header.startswith("Modbus;Inverter;Mfg;Mod;")
        assert rep.is_file()
    finally:
        os.chdir(orig_cwd)


def test_cli_nested_audit_fix_and_honest_failure_exit_codes(tmp_path: Path) -> None:
    nested = tmp_path / "SMA" / "STP" / "WebdynSunPM" / "INV_SMA_STP.csv"
    nested.parent.mkdir(parents=True)
    nested.write_text(
        "Modbus;Inverter;SMA;STP;;;;;;;\r\n"
        "1;3;30775;U32;;Active Power;RealPower;1.000000;0.000000;W;4\r\n",
        encoding="utf-8",
    )
    cli_main(["audit", str(tmp_path), "--fix"])
    assert ";P_AC;" in nested.read_text(encoding="utf-8")

    # Missing path for duplicates -> exit 1
    with pytest.raises(SystemExit) as exc_dup:
        cli_main(["duplicates", "--path", str(tmp_path / "nonexistent")])
    assert exc_dup.value.code == 1

    # Restore on empty store -> exit 1
    with pytest.raises(SystemExit) as exc_res:
        cli_main(["restore", "--store-dir", str(tmp_path / "empty_store")])
    assert exc_res.value.code == 1


def test_range_consolidator_bit_overlap_nonfinite_and_colliding_merge(tmp_path: Path) -> None:
    # Bit-level overlap: U16 word at 100 collides with BITS at 100_0_4
    word_slots = _occupied_slots("3", "100", "U16")
    bit_slots = _occupied_slots("3", "100_0_4", "BITS")
    assert word_slots & bit_slots

    # Disjoint bit slices on same word do NOT collide
    assert not (_occupied_slots("3", "100_0_4", "BITS") & _occupied_slots("3", "100_4_4", "BITS"))

    # Non-finite CoefA/CoefB and invalid action normalized safely
    norm = _normalize_row(
        ["1", "3", "100", "U16", "", "Power;Aux", "P_AC", "nan", "inf", "W", "999"],
        set(),
    )
    assert norm is not None
    assert norm[7] == "1.000000"
    assert norm[8] == "0.000000"
    assert norm[10] == "4"

    # Two colliding filenames under different folders both get merged into one Generic CSV
    root = tmp_path / "cat"
    f1 = root / "dir1" / "INV_Acme_X1.csv"
    f2 = root / "dir2" / "INV_Acme_X1.csv"
    f1.parent.mkdir(parents=True)
    f2.parent.mkdir(parents=True)
    f1.write_text(
        "Modbus;Inverter;Acme;X1;;;;;;;\r\n1;3;100;U16;;Power;P_AC;1.000000;0.000000;W;4\r\n",
        encoding="utf-8",
    )
    f2.write_text(
        "Modbus;Inverter;Acme;X1;;;;;;;\r\n1;3;101;U16;;Frequency;FREQ;0.010000;0.000000;Hz;4\r\n",
        encoding="utf-8",
    )
    consolidate_directory(root, generate_ini=False)
    merged = list(root.rglob("*.csv"))
    assert len(merged) == 1
    rows = list(csv.reader(merged[0].read_text(encoding="utf-8").splitlines(), delimiter=";"))[1:]
    addrs = {r[2] for r in rows}
    assert addrs == {"100", "101"}


def test_report_generator_honest_invalid_status_and_full_tag_aggregation(tmp_path: Path) -> None:
    bad_csv = tmp_path / "INV_BadMfg_Broken.csv"
    bad_csv.write_text(
        "Modbus;Inverter;BadMfg;Broken;;;;;;;\r\n1;3;-50;U16;;BadAddr;P_AC;1.0;0.0;W;4\r\n",
        encoding="utf-8",
    )
    # Valid CSV with 12 distinct tags (>10) to prove directory aggregation doesn't drop rank >10
    many_tags = tmp_path / "INV_GoodMfg_ManyTags.csv"
    lines = ["Modbus;Inverter;GoodMfg;ManyTags;;;;;;;"]
    for i in range(1, 13):
        lines.append(f"{i};3;{100 + i};U16;;Param {i};TAG_{i:02d};1.0;0.0;;4")
    many_tags.write_text("\r\n".join(lines) + "\r\n", encoding="utf-8")

    stats = analyze_definitions_directory(tmp_path)
    assert stats.invalid_files == 1
    assert "TAG_12" in stats.tag_distribution

    md = generate_directory_technical_report(tmp_path)
    assert "Zéro Bloquant" not in md
    assert "1 Bloquant(s)" in md
    assert "(0 erreur bloquante, 0 régression)" not in md
    assert "0/1 Valides" in md


def test_gui_inspect_excel_sheets_blocks_zip_bomb(tmp_path: Path) -> None:
    fake_xlsx = tmp_path / "bomb.xlsx"
    with zipfile.ZipFile(fake_xlsx, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/worksheets/sheet1.xml", "x" * 2048)
    with patch("DefFileGenerator.extractor.MAX_EXCEL_ARCHIVE_MEMBER_BYTES", 512):
        sheets = _inspect_excel_sheets(str(fake_xlsx))
    assert sheets == []


def test_catalog_readme_works_under_ancestor_named_sources(tmp_path: Path) -> None:
    cat = tmp_path / "sources" / "catalog"
    wpm = cat / "Acme" / "Pro" / "WebdynSunPM"
    child_src = cat / "Acme" / "Pro" / "sources" / "WebdynSunPM"
    wpm.mkdir(parents=True)
    child_src.mkdir(parents=True)
    (wpm / "INV_Acme_Pro_Generic.csv").write_text(
        "Modbus;Inverter;Acme;Pro Generic;;;;;;;\r\n1;3;100;U16;;Power;P_AC;1.0;0.0;W;4\r\n",
        encoding="utf-8",
    )
    (child_src / "INV_Ignored_Source.csv").write_text(
        "Modbus;Inverter;Acme;Ignored;;;;;;;\r\n",
        encoding="utf-8",
    )
    rm = generate_catalog_readme(cat, title="Test Catalog")
    txt = rm.read_text(encoding="utf-8")
    assert "**1 definition files**" in txt


def test_web_knowledge_stats_reads_packaged_json() -> None:
    client = TestClient(app)
    res = client.get("/api/knowledge-stats")
    assert res.status_code == 200
    data = json.loads(res.text)
    assert data["total_mappings"] > 10_000
