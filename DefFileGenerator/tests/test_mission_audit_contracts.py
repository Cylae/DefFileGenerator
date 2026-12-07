"""
Comprehensive mission audit regression and contract suite.

Covers:
  1. Unicode tag normalization (NFC vs NFD), collisions, supplied tags, and default empty tags
  2. WebdynSunPM 11-column schema, bit slices, STRING multi-register spans (900_30 + 915_20 vs 914_20),
     and deterministic duplicate suffixes
  3. WebdynSun Classic (.ini) exact field delimiters, mixed-width requests, 32- vs 33-register
     splitting, 1-based varPosition resets, and 64-bit diagnostics
  4. Real fixture end-to-end tracing through CLI (WebdynSunPM + WebdynSun Classic) and SunSpec
  5. Web Studio upload/convert/validate/bundle flows, CP1252/BOM encodings, CSV quoting,
     malformed inputs, Windows paths, and atomic output preservation on failure
"""

from __future__ import annotations

import csv
import io
import os
import zipfile
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from DefFileGenerator.def_gen import Generator, GeneratorConfig, run_generator
from DefFileGenerator.discovery.definition_exporter import DefinitionExporter
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    CanonicalRegisterRecord,
    ExportTarget,
    RegisterDataType,
)
from DefFileGenerator.io_utils import staged_text_output
from DefFileGenerator.main import main as cli_main
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.sunspec import (
    BASE_ADDRESS_0,
    COMMON_MODEL_LEN_STANDARD,
    SunSpecDefinitionGenerator,
    SunSpecGenerationTarget,
    SunSpecProfileGeneration,
    SunSpecTopology,
)
from DefFileGenerator.webdynsun_ini import (
    convert_sunpm_csv_to_webdynsun_ini,
    render_webdynsun_ini_from_rows,
    verify_webdynsun_ini,
)
from web.app import app

FIXTURE_JSON = Path(__file__).parent / "fixtures" / "chint_dtsu666_sample.json"


def test_tag_generation_nfkd_nfc_nfd_collisions_and_supplied_tags(tmp_path: Path) -> None:
    in_csv = tmp_path / "tags_input.csv"
    in_csv.write_text(
        "Address,Name,Type,Tag,Unit\n"
        "100,Temp\u00e9rature onduleur,U16,,C\n"
        "101,Tempe\u0301rature onduleur,U16,,C\n"
        "102,Temperature onduleur,U16,,C\n"
        "103,Custom Sensor,U16,CUSTOM_TAG,W\n",
        encoding="utf-8",
    )
    out_csv = tmp_path / "INV_Test_Tags.csv"
    ok = run_generator(
        GeneratorConfig(
            input_file=str(in_csv),
            output=str(out_csv),
            manufacturer="TestVendor",
            model="M1",
            strict_validation=True,
        )
    )
    assert ok is True
    rows = list(csv.reader(io.StringIO(out_csv.read_text(encoding="utf-8")), delimiter=";"))[1:]
    assert len(rows) == 4
    # Display labels preserved in original form; folded ASCII slugs deduplicated deterministically
    assert rows[0][5] == "Temp\u00e9rature onduleur"
    assert rows[0][6] == "temperature_onduleur"
    assert rows[1][5] == "Tempe\u0301rature onduleur"
    assert rows[1][6] == "temperature_onduleur_1"
    assert rows[2][6] == "temperature_onduleur_2"
    assert rows[3][6] == "CUSTOM_TAG"


def test_discovery_exporter_blank_default_tag_and_deterministic_suffixes() -> None:
    model = CanonicalEquipmentModel(
        manufacturer="TestVendor",
        model="ModelX",
        category="Inverter",
        registers=[
            CanonicalRegisterRecord(
                id="r1",
                name="Voltage",
                address=10,
                read_fc=3,
                data_type=RegisterDataType.U16,
                canonical_sunpm_tag=None,
            ),
            CanonicalRegisterRecord(
                id="r2",
                name="Voltage",
                address=11,
                read_fc=3,
                data_type=RegisterDataType.U16,
                canonical_sunpm_tag=None,
            ),
            CanonicalRegisterRecord(
                id="r3",
                name="Voltage",
                address=12,
                read_fc=3,
                data_type=RegisterDataType.U16,
                canonical_sunpm_tag="U_AC_1",
            ),
        ],
    )
    csv_text = DefinitionExporter().export(model, target=ExportTarget.WEBDYN_SUNPM)
    rows = list(csv.reader(io.StringIO(csv_text), delimiter=";"))[1:]
    assert [r[5] for r in rows] == ["Voltage", "Voltage_2", "Voltage_3"]
    assert [r[6] for r in rows] == ["", "", "U_AC_1"]


def test_webdynsunpm_string_spans_and_bit_ranges(tmp_path: Path) -> None:
    gen = Generator()

    # Non-overlapping: 900_30 occupies 900..914 (15 regs), 915_20 occupies 915..924 (10 regs)
    ok_csv = tmp_path / "INV_Test_SpanOK.csv"
    ok_csv.write_bytes(
        b"Modbus;Inverter;TestVendor;SpanOK;;;;;;;\r\n"
        b"1;3;900_30;STRING;;String A;;1.000000;0.000000;;4\r\n"
        b"2;3;915_20;STRING;;String B;;1.000000;0.000000;;4\r\n"
        b"3;3;950_0_1;BITS;;Bit 0;;1.000000;0.000000;;4\r\n"
        b"4;3;950_15_1;BITS;;Bit 15;;1.000000;0.000000;;4\r\n"
    )
    detail_ok = gen.validate_csv_detailed(
        str(ok_csv), strict=True, check_overlap=True, strict_overlap=True
    )
    assert detail_ok.is_valid, detail_ok.issues
    pillars_ok, issues_ok = verify_file_pillars(ok_csv, strict_crlf=True)
    assert pillars_ok, issues_ok

    # Overlapping: 900_30 occupies 900..914, so 914_20 overlaps register 914
    bad_csv = tmp_path / "INV_Test_SpanOverlap.csv"
    bad_csv.write_bytes(
        b"Modbus;Inverter;TestVendor;SpanOverlap;;;;;;;\r\n"
        b"1;3;900_30;STRING;;String A;;1.000000;0.000000;;4\r\n"
        b"2;3;914_20;STRING;;String B;;1.000000;0.000000;;4\r\n"
    )
    detail_bad = gen.validate_csv_detailed(
        str(bad_csv), strict=True, check_overlap=True, strict_overlap=True
    )
    assert not detail_bad.is_valid
    assert any("overlap" in iss.message.lower() for iss in detail_bad.issues)

    # Bit bounds outside 0..15 rejected
    assert not Generator.validate_address("950_15_2", "BITS")
    assert not Generator.validate_address("950_16_1", "BITS")


def test_webdynsun_classic_32_vs_33_split_delimiters_and_unsupported_64bit() -> None:
    # Exact 32 registers (16 contiguous U32 words = 32 registers) fit in a single request
    rows_32 = [
        [str(i + 1), "3", str(100 + i * 2), "U32", "", f"Var_{i}", "", "1", "0", "W", "4"]
        for i in range(16)
    ]
    ini_32, skipped_32 = render_webdynsun_ini_from_rows(rows_32)
    assert skipped_32 == []
    assert "1;Req1;3;0;100;32;1;2;;" in ini_32
    assert "2;Req2;" not in ini_32

    # 33 registers (33 contiguous U16 words) must split into Req1 (32) + Req2 (1) with varPosition=1
    rows_33 = [
        [str(i + 1), "3", str(200 + i), "U16", "", f"Reg_{i}", "", "1", "0", "V", "4"]
        for i in range(33)
    ]
    rows_33.append(["34", "3", "500", "I64", "", "HugeCounter", "", "1", "0", "Wh", "4"])
    ini_33, skipped_33 = render_webdynsun_ini_from_rows(rows_33)
    assert len(skipped_33) == 1
    assert "HugeCounter" in skipped_33[0]
    assert "1;Req1;3;0;200;32;1;2;;" in ini_33
    assert "2;Req2;3;0;232;1;1;2;;" in ini_33
    assert "33;2;Reg_32;3;2;1;;;1;0;V;4" in ini_33

    # Verify exact 12 semicolon-separated fields (11 delimiters) in every Modbus_VariablesTables line
    in_vars = False
    var_lines: list[str] = []
    for line in ini_33.splitlines():
        s = line.strip()
        if s == "Modbus_VariablesTables={":
            in_vars = True
            continue
        if s == "}":
            in_vars = False
            continue
        if in_vars and s and not s.startswith("#"):
            var_lines.append(s)
            assert s.count(";") == 11, f"Expected 12 fields (11 ';') in {s}"
    assert len(var_lines) == 33


def test_real_fixtures_across_all_output_profiles_and_cli(tmp_path: Path) -> None:
    assert FIXTURE_JSON.is_file()
    sunpm_out = tmp_path / "MET_CHINT_DTSU666_CLI.csv"

    # 1. CLI extraction + generation -> WebdynSunPM CSV
    cli_main(
        [
            "run",
            str(FIXTURE_JSON),
            "-o",
            str(sunpm_out),
            "--manufacturer",
            "CHINT",
            "--model",
            "DTSU666",
            "--category",
            "Meter",
        ]
    )
    assert sunpm_out.is_file()
    ok_pm, issues_pm = verify_file_pillars(sunpm_out, strict_crlf=True, check_filename=False)
    assert ok_pm, issues_pm

    # 2. Convert WebdynSunPM -> WebdynSun Classic (.ini)
    ini_out = tmp_path / "MET_CHINT_DTSU666_CLI.ini"
    ok_ini, skipped = convert_sunpm_csv_to_webdynsun_ini(sunpm_out, ini_out)
    assert ok_ini is True
    assert skipped == []
    valid_ini, ini_issues = verify_webdynsun_ini(ini_out)
    assert valid_ini, ini_issues

    # 3. SunSpec profile -> WebdynSunPM CSV
    ss_dir = tmp_path / "sunspec_out"
    ss_res = SunSpecDefinitionGenerator().generate(
        SunSpecGenerationTarget(
            prefix="INV",
            manufacturer="SunSpecVendor",
            model_name="S103",
            profile=SunSpecProfileGeneration.LEGACY,
            topology=SunSpecTopology.THREE_PHASE,
            model_ids=[1, 103, 160],
            base_address=BASE_ADDRESS_0,
            common_model_length=COMMON_MODEL_LEN_STANDARD,
            repeating_counts={160: 2},
        ),
        output_dir=ss_dir,
        force_overwrite=True,
    )
    assert ss_res.is_valid, ss_res.issues
    assert ss_res.register_count > 30
    ok_ss, issues_ss = verify_file_pillars(ss_res.output_path, strict_crlf=True)
    assert ok_ss, issues_ss


def test_web_studio_encodings_quoting_failure_and_atomic_preservation(tmp_path: Path) -> None:
    with TestClient(app) as client:
        # CP1252 CSV with quoted commas
        cp1252_csv = (
            'Register,Name,Data Type,Unit,Scale,Access\r\n100,"Température, onduleur",U16,°C,0.1,R\r\n'
        ).encode("cp1252")
        r_cp = client.post(
            "/api/convert",
            files={"file": ("cp1252.csv", cp1252_csv, "text/csv")},
            data={"manufacturer": "Test", "model": "CP", "tag": "false"},
        )
        assert r_cp.status_code == 200
        payload = r_cp.json()
        assert payload["success"] is True
        assert payload["register_count"] == 1
        assert "Température, onduleur" in payload["csv_content"]

        # Truncated/corrupt PDF returns 400 error payload rather than 500
        r_bad_pdf = client.post(
            "/api/convert",
            files={"file": ("truncated.pdf", b"%PDF-1.4\ntruncated", "application/pdf")},
        )
        assert r_bad_pdf.status_code == 400

        # Bundle download endpoint for an existing production definition produces valid ZIP
        r_bundle = client.get("/api/library/INV_FoxESS_P3_H3_Pro_Generic.csv/bundle")
        assert r_bundle.status_code == 200
        with zipfile.ZipFile(io.BytesIO(r_bundle.content)) as zf:
            names = zf.namelist()
            assert any(n.endswith(".csv") for n in names)
            assert any(n.endswith(".ini") for n in names)

    # Atomic preservation on generator failure & classic converter failure
    existing_csv = tmp_path / "existing.csv"
    existing_csv.write_bytes(b"KEEP_CSV_INTACT")
    ok_fail = run_generator(
        GeneratorConfig(
            input_file=str(tmp_path / "missing_input.csv"),
            output=str(existing_csv),
            manufacturer="Test",
            model="Fail",
        )
    )
    assert ok_fail is False
    assert existing_csv.read_bytes() == b"KEEP_CSV_INTACT"

    # Non-existent dir / empty input preserves existing INI
    existing_ini = tmp_path / "existing.ini"
    existing_ini.write_bytes(b"KEEP_INI_INTACT")
    bad_csv = tmp_path / "bad_header.csv"
    bad_csv.write_text("bad;header\r\n", encoding="utf-8")
    try:
        convert_sunpm_csv_to_webdynsun_ini(bad_csv, existing_ini)
    except ValueError:
        pass
    assert existing_ini.read_bytes() == b"KEEP_INI_INTACT"


def test_windows_spaces_duplicate_headers_discovery_upload_and_interrupted_write(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    # 1. Windows path containing spaces and accents + duplicate CSV synonym headers
    spaced_dir = tmp_path / "Onduleur Solis (Été 2026)"
    spaced_dir.mkdir(parents=True)
    src_csv = spaced_dir / "map v1.csv"
    src_csv.write_text(
        "Register,Description,Data Type,Unit,Scale,Access,Description\r\n"
        "100,Active Power,U16,W,1,R,Active Power Duplicate\r\n",
        encoding="utf-8",
    )
    out_csv = spaced_dir / "INV Solis Output.csv"
    cli_main(
        [
            "run",
            str(src_csv),
            "-o",
            str(out_csv),
            "--manufacturer",
            "Solis",
            "--model",
            "S6",
            "--category",
            "Inverter",
            "--force",
        ]
    )
    assert out_csv.is_file()
    ok_win, issues_win = verify_file_pillars(out_csv, strict_crlf=True, check_filename=False)
    assert ok_win, issues_win

    # 2. Web Studio /api/convert -> /api/validate AND /api/discovery/upload (sectioned JSON + empty query)
    json_payload = (
        b'{"manufacturer":"CHINT","model":"DTSU666","holding_registers":'
        b'[{"address":0,"name":"Software Version","data_type":"U16","unit":"","factor":1},'
        b'{"address":8192,"name":"Grid Voltage A","data_type":"F32","unit":"V","factor":0.1}]}'
    )
    with TestClient(app) as client:
        r_conv = client.post(
            "/api/convert",
            files={
                "file": (
                    "chint_conv.csv",
                    b"Register,Name,Data Type,Unit,Scale,Access\r\n0,Software Version,U16,,1,R\r\n",
                    "text/csv",
                )
            },
            data={"manufacturer": "CHINT", "model": "DTSU666", "category": "Meter"},
        )
        assert r_conv.status_code == 200
        conv_body = r_conv.json()
        assert conv_body["success"] is True
        assert conv_body["is_valid"] is True
        assert conv_body["csv_content"].startswith("Modbus;Meter;CHINT;DTSU666;")

        r_val = client.post(
            "/api/validate",
            files={
                "file": (
                    conv_body["filename"],
                    conv_body["csv_content"].encode("utf-8"),
                    "text/csv",
                )
            },
        )
        assert r_val.status_code == 200
        assert r_val.json()["valid"] is True

        resp = client.post(
            "/api/discovery/upload",
            files={"file": ("chint_auto.json", json_payload, "application/json")},
            data={"query": "", "target_format": "webdyn_sunpm"},
        )
        assert resp.status_code == 200
        body = resp.json()
        assert body["success"] is True, body.get("error_message")
        assert body["manufacturer"] == "CHINT"
        assert body["model"] == "DTSU666"
        assert body["register_count"] == 2
        assert body["csv_content"].startswith("Modbus;Meter;CHINT;DTSU666;")

    # 3. Interrupted staged_text_output preserves existing file and cleans up .tmp files
    target_atomic = tmp_path / "atomic_target.csv"
    target_atomic.write_text("KEEP_ORIGINAL_ATOMIC", encoding="utf-8")

    def _boom_replace(src: str, dst: str) -> None:
        raise OSError("simulated atomic replace crash")

    monkeypatch.setattr(os, "replace", _boom_replace)
    with pytest.raises(OSError, match="simulated atomic replace crash"):
        with staged_text_output(str(target_atomic), encoding="utf-8") as fh:
            fh.write("PARTIAL_CORRUPTED")
    assert target_atomic.read_text(encoding="utf-8") == "KEEP_ORIGINAL_ATOMIC"
    assert list(tmp_path.glob("*.tmp")) == []
