"""Tests for DefinitionCompiler, QualityScorecard, and closed-loop Modbus loopback verifier."""

from __future__ import annotations

import csv
import json
import zipfile
from pathlib import Path

import openpyxl
import pytest

from DefFileGenerator.core.compiler import CompileOptions, DefinitionCompiler
from DefFileGenerator.core.ir import TagAttribution as IRTagAttribution
from DefFileGenerator.core.ir import validate_ir_schema
from DefFileGenerator.main import main as cli_main
from DefFileGenerator.semantics import audit_definitions_directory, infer_sunpm_tag_explained
from DefFileGenerator.virtual_lab.modbus_sim import verify_definition_loopback


def test_compile_rows_full_pipeline_with_ini_scorecard_and_loopback(tmp_path: Path) -> None:
    rows = [
        {
            "RegisterType": "Input",
            "Address": "30020",
            "Type": "U64",
            "Name": "Total Energy (kWh)",
            "Factor": "x0.1",
            "Unit": "",
            "Action": "4",
        },
        {
            "RegisterType": "Holding",
            "Address": "40001",
            "Type": "U16",
            "Name": "Device Status",
            "Factor": "1",
            "Unit": "",
            "Action": "4",
        },
        {
            "RegisterType": "Holding",
            "Address": "40002",
            "Type": "F32",
            "Name": "Active Power (W)",
            "Factor": "1",
            "Unit": "",
            "Action": "4",
        },
        {
            "RegisterType": "Holding",
            "Address": "40004",
            "Type": "U32",
            "Name": "DC Voltage (V)",
            "Factor": "0.1",
            "Unit": "",
            "Action": "4",
        },
        # Duplicate of 40001 -> dropped under deduplicate_policy="drop"
        {
            "RegisterType": "Holding",
            "Address": "40001",
            "Type": "U16",
            "Name": "Duplicate Status",
            "Factor": "1",
            "Unit": "",
            "Action": "4",
        },
    ]

    out_csv = tmp_path / "compiled.csv"
    out_ini = tmp_path / "compiled.ini"
    opts = CompileOptions(
        manufacturer="SolarLab",
        model="Pro100",
        category="Inverter",
        address_convention="modicon5",
        byte_order="ABCD",
        sort_registers=True,
        deduplicate_policy="drop",
        canonicalize_units=True,
        extract_units_from_name=True,
        emit_classic_ini=True,
        ini_split_64bit=True,
        ini_optimize=True,
        verify_loopback=True,
    )

    res = DefinitionCompiler().compile_rows(rows, opts, output_csv=out_csv, output_ini=out_ini)
    assert res.success is True
    assert res.is_valid is True
    assert res.register_count == 4
    assert out_csv.is_file()
    assert out_ini.is_file()
    assert res.ini_stats is not None
    assert res.ini_stats["split64_count"] == 1
    assert res.loopback is not None
    assert res.loopback["passed"] is True
    assert res.loopback["csv_signals_verified"] == 4
    assert res.loopback["ini_signals_verified"] >= 3
    assert res.scorecard.score >= 85
    assert res.scorecard.grade in {"A+", "A", "B"}

    # Verify byte-order ABCD applied to F32/U32/U64 and sorted order
    parsed = list(csv.reader(out_csv.read_text(encoding="utf-8").splitlines(), delimiter=";"))
    assert parsed[1][3] == "U16"
    assert parsed[2][3] == "F32"
    assert parsed[3][3] == "U32"
    assert parsed[4][3] == "U64"


def test_compile_file_excel_with_mixed_types_ini_fallback(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Holding Registers"
    ws.append(["Address", "Name", "Type", "Unit", "Factor"])
    ws.append([100, "Grid Voltage (V)", "U16", "", "0.1"])
    ws.append([101, "Status Byte", "U8", "", "1"])
    ws.append([102, "Serial", "STRING_8", "", "1"])

    xlsx_path = tmp_path / "device.xlsx"
    wb.save(xlsx_path)

    out_csv = tmp_path / "device.csv"
    out_ini = tmp_path / "device.ini"
    opts = CompileOptions(
        manufacturer="ExcelMfg",
        model="M1",
        emit_classic_ini=True,
        ini_split_64bit=True,
        verify_loopback=True,
    )

    res = DefinitionCompiler().compile_file(xlsx_path, opts, output_csv=out_csv, output_ini=out_ini)
    assert res.success is True
    assert res.register_count == 3
    assert out_ini.is_file()
    assert any(d.get("code") == "INI_FALLBACK_NO_SPLIT64" for d in res.diagnostics)
    assert res.loopback is not None
    assert res.loopback["passed"] is True
    assert res.loopback["csv_signals_verified"] == 2  # U16 + U8; STRING skipped
    assert res.loopback["skipped_non_numeric"] == 1


def test_compile_strict_dedup_preserves_existing_output(tmp_path: Path) -> None:
    out_csv = tmp_path / "existing.csv"
    out_csv.write_text("KEEP_ME", encoding="utf-8")

    rows = [
        {"RegisterType": "3", "Address": "10", "Type": "U16", "Name": "A", "Action": "4"},
        {"RegisterType": "3", "Address": "10", "Type": "U16", "Name": "B", "Action": "4"},
    ]
    opts = CompileOptions(deduplicate_policy="strict")
    with pytest.raises(ValueError, match="Duplicate or overlapping"):
        DefinitionCompiler().compile_rows(rows, opts, output_csv=out_csv)

    assert out_csv.read_text(encoding="utf-8") == "KEEP_ME"


def test_verify_definition_loopback_handles_all_swaps(tmp_path: Path) -> None:
    csv_path = tmp_path / "swaps.csv"
    csv_path.write_text(
        "\n".join(
            [
                "Modbus;Inverter;Lab;Swap;;;;;;;",
                "1;3;10;F32;;F_ABCD;;1.000000;0.000000;W;4",
                "2;3;12;F32_W;;F_CDAB;;1.000000;0.000000;W;4",
                "3;3;14;F32_B;;F_BADC;;1.000000;0.000000;W;4",
                "4;3;16;F32_WB;;F_DCBA;;1.000000;0.000000;W;4",
                "5;3;20;I64_WB;;I64_DCBA;;0.001000;0.000000;kWh;4",
                "6;3;30_4_4;BITS;;BIT_SLICE;;1.000000;0.000000;;4",
            ]
        )
        + "\n",
        encoding="utf-8",
    )
    report = verify_definition_loopback(csv_path)
    assert report["passed"] is True, report["mismatches"]
    assert report["csv_signals_verified"] == 6


def _write_minimal_docx(dest: Path) -> None:
    document_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Address</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Name</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Type</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Unit</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Factor</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>40001</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Grid Voltage</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>U16</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>V</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>0.1</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>40002</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Active Power</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>I32</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>W</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>"""
    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
    with zipfile.ZipFile(dest, "w") as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", document_xml)


def _build_scanned_pdf_bytes() -> bytes:
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R >>",
        b"<< /Length 0 >>\nstream\n\nendstream",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offsets: list[int] = []
    for num, body in enumerate(objects, start=1):
        offsets.append(len(out))
        out.extend(f"{num} 0 obj\n".encode() + body + b"\nendobj\n")
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode())
    for off in offsets:
        out.extend(f"{off:010d} 00000 n \n".encode())
    out.extend(
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode()
    )
    return bytes(out)


def test_compile_file_and_cli_universal_formats(tmp_path: Path) -> None:
    md_path = tmp_path / "manual.md"
    md_path.write_text(
        "# Holding Registers\n\n"
        "| Address | Name | Type | Unit | Factor |\n"
        "|---|---|---|---|---|\n"
        "| 40001 | Grid Voltage | U16 | V | 0.1 |\n"
        "| 40002 | Grid Frequency | U16 | Hz | 0.01 |\n",
        encoding="utf-8",
    )

    html_path = tmp_path / "manual.html"
    html_path.write_text(
        "<html><body><table>"
        "<tr><th>Address</th><th>Name</th><th>Type</th><th>Unit</th><th>Scale</th></tr>"
        "<tr><td>40010</td><td>Active Power</td><td>I32</td><td>W</td><td>1</td></tr>"
        "<tr><td>40012</td><td>Total Energy</td><td>U32</td><td>kWh</td><td>0.1</td></tr>"
        "</table></body></html>",
        encoding="utf-8",
    )

    docx_path = tmp_path / "manual.docx"
    _write_minimal_docx(docx_path)

    yaml_path = tmp_path / "manual.yaml"
    yaml_path.write_text(
        "holding_registers:\n"
        "  - address: 40001\n"
        "    name: Grid Voltage\n"
        "    type: U16\n"
        "    unit: V\n"
        "    factor: 0.1\n"
        "  - address: 40002\n"
        "    name: Active Power\n"
        "    type: I32\n"
        "    unit: W\n"
        "    factor: 1\n",
        encoding="utf-8",
    )

    sunspec_path = tmp_path / "model_103.json"
    sunspec_path.write_text(
        json.dumps(
            {
                "id": 103,
                "base_address": 40070,
                "group": {
                    "name": "inverter",
                    "type": "group",
                    "points": [
                        {"name": "ID", "type": "uint16", "size": 1, "value": 103},
                        {"name": "L", "type": "uint16", "size": 1, "value": 50},
                        {
                            "name": "W",
                            "label": "Active Power",
                            "type": "int16",
                            "size": 1,
                            "units": "W",
                            "sf": "W_SF",
                        },
                        {"name": "W_SF", "label": "Power Scale", "type": "sunssf", "size": 1},
                    ],
                },
            }
        ),
        encoding="utf-8",
    )

    api_dir = tmp_path / "api_compiled"
    cli_dir = tmp_path / "cli_compiled"
    api_dir.mkdir()
    cli_dir.mkdir()

    sources = [
        ("md", md_path),
        ("html", html_path),
        ("docx", docx_path),
        ("yaml", yaml_path),
        ("sunspec", sunspec_path),
    ]
    compiler = DefinitionCompiler()
    for label, src in sources:
        out_csv = api_dir / f"INV_UniMfg_{label}.csv"
        out_ini = api_dir / f"INV_UniMfg_{label}.ini"
        export_dir = api_dir / f"exports_{label}"
        res = compiler.compile_file(
            src,
            CompileOptions(
                manufacturer="UniMfg",
                model=f"Mod_{label}",
                emit_classic_ini=True,
                export_targets=["ir_json", "home_assistant"],
            ),
            output_csv=out_csv,
            output_ini=out_ini,
            export_dir=export_dir,
        )
        assert res.success is True, f"{label} compile_file failed: {res.validation.issues}"
        assert res.is_valid is True
        assert res.register_count >= 2
        assert res.ir_model is not None
        assert validate_ir_schema(res.ir_model.model_dump(mode="json")) == []
        assert out_csv.is_file()
        assert out_ini.is_file()
        assert (export_dir / f"INV_UniMfg_{label}_ir_v3.json").is_file()
        assert (export_dir / f"INV_UniMfg_{label}_home_assistant.yaml").is_file()

        cli_csv = cli_dir / f"INV_CliMfg_{label}.csv"
        cli_exports = cli_dir / f"exports_{label}"
        cli_main(
            [
                "compile",
                str(src),
                "--manufacturer",
                "CliMfg",
                "--model",
                f"Cli_{label}",
                "-o",
                str(cli_csv),
                "--target",
                "ir_json",
                "--export-dir",
                str(cli_exports),
            ]
        )
        assert cli_csv.is_file()
        assert (cli_exports / f"INV_CliMfg_{label}_ir_v3.json").is_file()

    audit_reports = audit_definitions_directory(api_dir)
    assert len(audit_reports) == len(sources)
    for csv_path_str, report in audit_reports.items():
        assert report.is_valid is True, f"{csv_path_str}: {report.errors}"
        assert report.errors == []


def test_cli_surfaces_scanned_pdf_ocr_error_and_supported_formats(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    scanned_pdf = tmp_path / "scanned.pdf"
    scanned_pdf.write_bytes(_build_scanned_pdf_bytes())

    diag_json = tmp_path / "diag.json"
    out_csv = tmp_path / "out.csv"

    with pytest.raises(SystemExit) as exc_compile:
        cli_main(
            [
                "compile",
                str(scanned_pdf),
                "--manufacturer",
                "TestMfg",
                "--model",
                "Scanned",
                "-o",
                str(out_csv),
                "--diagnostics",
                str(diag_json),
            ]
        )
    assert exc_compile.value.code == 1
    captured = capsys.readouterr()
    assert "E_PDF_SCANNED_OCR_REQUIRED" in captured.err
    diag_payload = json.loads(diag_json.read_text(encoding="utf-8"))
    assert any(ev.get("code") == "E_PDF_SCANNED_OCR_REQUIRED" for ev in diag_payload["events"])

    with pytest.raises(SystemExit) as exc_extract:
        cli_main(["extract", str(scanned_pdf), "-o", str(out_csv)])
    assert exc_extract.value.code == 1
    captured = capsys.readouterr()
    assert "E_PDF_SCANNED_OCR_REQUIRED" in captured.err

    bogus = tmp_path / "bad.unsupported"
    bogus.write_text("x", encoding="utf-8")
    with pytest.raises(SystemExit) as exc_ext:
        cli_main(["extract", str(bogus), "-o", str(out_csv)])
    assert exc_ext.value.code == 1
    captured = capsys.readouterr()
    for expected_ext in (".md", ".html", ".docx", ".yaml", ".pdf"):
        assert expected_ext in captured.err


def test_compile_rows_and_semantics_tag_attribution_audit_interop(tmp_path: Path) -> None:
    sem_attr = infer_sunpm_tag_explained(
        "MPPT 1 Voltage", equipment_type="Inverter", unit="V", dtype="U16", fc="4"
    )
    assert sem_attr.tag == "U_DC_MPPT_1"
    ir_attr = IRTagAttribution.model_validate(sem_attr)
    assert ir_attr.tag == "U_DC_MPPT_1"
    assert ir_attr.source_rule == sem_attr.source_rule

    rows = [
        {
            "RegisterType": "4",
            "Address": "10",
            "Type": "U16",
            "Name": "MPPT 1 Voltage",
            "Unit": "V",
            "Action": "4",
        },
        {
            "RegisterType": "4",
            "Address": "11",
            "Type": "I32",
            "Name": "Active Power",
            "Unit": "W",
            "Action": "4",
        },
        {
            "RegisterType": "4",
            "Address": "13",
            "Type": "U32",
            "Name": "Total Energy",
            "Unit": "kWh",
            "Action": "4",
        },
        {
            "RegisterType": "3",
            "Address": "20",
            "Type": "U16",
            "Name": "Power On Command",
            "Unit": "",
            "Action": "1",
        },
    ]
    out_csv = tmp_path / "INV_SemMfg_S1.csv"
    res = DefinitionCompiler().compile_rows(
        rows,
        CompileOptions(manufacturer="SemMfg", model="S1", category="Inverter", auto_tag=True),
        output_csv=out_csv,
    )
    assert res.success is True
    assert res.scorecard.metrics["canonical_tag_pct"] == 100.0
    reports = audit_definitions_directory(tmp_path)
    assert reports[str(out_csv)].is_valid is True
    assert reports[str(out_csv)].errors == []

    # Verify unsupported extension error in compile_file raises ValueError cleanly
    bad_file = tmp_path / "bad.bin"
    bad_file.write_bytes(b"123")
    with pytest.raises(ValueError, match="Unsupported input extension"):
        DefinitionCompiler().compile_file(bad_file, CompileOptions(manufacturer="A", model="B"))


def test_compile_file_and_cli_preserve_strict_crlf_for_csv_and_ini(tmp_path: Path) -> None:
    from DefFileGenerator.catalog_service import verify_catalog
    from DefFileGenerator.production_governor import verify_file_pillars
    from DefFileGenerator.webdynsun_ini import _verify_ini_content, verify_webdynsun_ini

    src_csv = tmp_path / "input.csv"
    src_csv.write_text(
        "Address,RegisterType,Type,Name,Unit,Action\n"
        "10,Holding,U16,Grid Voltage,V,4\n"
        "11,Holding,I32,Active Power,W,4\n",
        encoding="utf-8",
    )

    api_range = tmp_path / "api_catalog" / "CrlfMfg" / "Range1"
    sunpm_dir = api_range / "WebdynSunPM"
    sun_dir = api_range / "WebdynSun"
    export_dir = tmp_path / "api_exports"
    out_csv = sunpm_dir / "INV_CrlfMfg_R1.csv"
    out_ini = sun_dir / "INV_CrlfMfg_R1.ini"

    res = DefinitionCompiler().compile_file(
        src_csv,
        CompileOptions(
            manufacturer="CrlfMfg",
            model="R1",
            category="Inverter",
            emit_classic_ini=True,
            export_targets=("webdyn_sunpm", "webdyn_classic"),
        ),
        output_csv=out_csv,
        output_ini=out_ini,
        export_dir=export_dir,
    )
    assert res.success is True
    assert "\r\n" in res.csv_content
    assert "\n" not in res.csv_content.replace("\r\n", "")
    assert res.ini_content is not None
    assert "\r\n" in res.ini_content
    assert "\n" not in res.ini_content.replace("\r\n", "")
    assert res.exported_targets["webdyn_classic"].success is True
    assert res.exported_targets["webdyn_sunpm"].success is True

    for csv_file in (out_csv, export_dir / "INV_CrlfMfg_R1.csv"):
        raw = csv_file.read_bytes()
        assert b"\r\n" in raw
        assert b"\n" not in raw.replace(b"\r\n", b"")
        ok, issues = verify_file_pillars(csv_file, strict_crlf=True)
        assert ok, f"{csv_file}: {issues}"

    for ini_file in (out_ini, export_dir / "INV_CrlfMfg_R1.ini"):
        ini_raw = ini_file.read_bytes()
        assert b"\r\n" in ini_raw
        assert b"\n" not in ini_raw.replace(b"\r\n", b"")
        ok, issues = _verify_ini_content(ini_file, ini_raw)
        assert ok, f"{ini_file}: {issues}"
        assert verify_webdynsun_ini(ini_file)[0] is True

    cat_report = verify_catalog(tmp_path / "api_catalog")
    assert cat_report.passed is True, cat_report.errors

    cli_csv = tmp_path / "cli_out" / "INV_CliCrlf_R1.csv"
    cli_ini = tmp_path / "cli_out" / "INV_CliCrlf_R1.ini"
    cli_exp = tmp_path / "cli_exports"
    cli_main(
        [
            "compile",
            str(src_csv),
            "--manufacturer",
            "CliCrlf",
            "--model",
            "R1",
            "-o",
            str(cli_csv),
            "--emit-ini",
            str(cli_ini),
            "--target",
            "webdyn_classic",
            "--export-dir",
            str(cli_exp),
        ]
    )
    assert verify_file_pillars(cli_csv, strict_crlf=True)[0] is True
    assert verify_webdynsun_ini(cli_ini)[0] is True
    assert verify_webdynsun_ini(cli_exp / "INV_CliCrlf_R1.ini")[0] is True


def test_compile_rows_and_cli_run_non_utf8_encoding_windows_1252(tmp_path: Path) -> None:
    rows = [
        {
            "RegisterType": "4",
            "Address": "10",
            "Type": "I16",
            "Name": "Ambient Temp",
            "Unit": "°C",
            "Factor": "0.1",
            "Action": "4",
        }
    ]
    out_csv = tmp_path / "SEN_WinMfg_W1.csv"
    out_ini = tmp_path / "SEN_WinMfg_W1.ini"
    res = DefinitionCompiler().compile_rows(
        rows,
        CompileOptions(
            manufacturer="WinMfg",
            model="W1",
            category="Sensor",
            encoding="windows-1252",
            emit_classic_ini=True,
            export_targets=("ir_json",),
        ),
        output_csv=out_csv,
        output_ini=out_ini,
        export_dir=tmp_path / "exports",
    )
    assert res.success is True
    raw_csv = out_csv.read_bytes()
    assert b"\xb0C" in raw_csv
    assert b"\r\n" in raw_csv
    assert b"\n" not in raw_csv.replace(b"\r\n", b"")
    assert raw_csv.decode("windows-1252") == res.csv_content
    assert res.ir_model is not None
    assert res.ir_model.registers[0].unit == "°C"

    with pytest.raises(ValueError, match="incompatible with encoding"):
        DefinitionCompiler().compile_rows(
            rows,
            CompileOptions(manufacturer="WinMfg", model="W1", encoding="ascii"),
        )

    src_cp = tmp_path / "cp_input.csv"
    src_cp.write_bytes(
        "Address,RegisterType,Type,Name,Unit,Action\r\n10,Input,I16,Module Temp,°C,4\r\n".encode(
            "windows-1252"
        )
    )
    run_csv = tmp_path / "SEN_RunWin_W2.csv"
    run_exports = tmp_path / "run_exports"
    cli_main(
        [
            "run",
            str(src_cp),
            "--manufacturer",
            "RunWin",
            "--model",
            "W2",
            "--category",
            "Sensor",
            "--encoding",
            "windows-1252",
            "-o",
            str(run_csv),
            "--target",
            "ir_json",
            "--export-dir",
            str(run_exports),
        ]
    )
    assert b"\xb0C" in run_csv.read_bytes()
    ir_payload = json.loads((run_exports / "SEN_RunWin_W2_ir_v3.json").read_text(encoding="utf-8"))
    assert ir_payload["registers"][0]["unit"] == "°C"


def test_compile_target_guards_source_overwrite_and_requires_force(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    # 1. Source overwrite via export_dir target refused by compile_file and CLI compile --target
    src_ir_name = tmp_path / "INV_GuardMfg_G1_ir_v3.json"
    src_ir_name.write_text(
        json.dumps(
            {"registers": [{"address": 10, "name": "Grid Voltage", "type": "U16", "unit": "V"}]}
        ),
        encoding="utf-8",
    )
    safe_out_csv = tmp_path / "out" / "INV_GuardMfg_G1.csv"
    with pytest.raises(ValueError, match="must differ from source document"):
        DefinitionCompiler().compile_file(
            src_ir_name,
            CompileOptions(manufacturer="GuardMfg", model="G1", export_targets=("ir_json",)),
            output_csv=safe_out_csv,
            export_dir=tmp_path,
        )
    assert not safe_out_csv.exists()
    assert "Grid Voltage" in src_ir_name.read_text(encoding="utf-8")

    with pytest.raises(SystemExit) as exc_src:
        cli_main(
            [
                "compile",
                str(src_ir_name),
                "--manufacturer",
                "GuardMfg",
                "--model",
                "G1",
                "-o",
                str(safe_out_csv),
                "--target",
                "ir_json",
                "--export-dir",
                str(tmp_path),
            ]
        )
    assert exc_src.value.code == 1
    assert "must differ from source document" in capsys.readouterr().err
    assert not safe_out_csv.exists()

    # 2. Existing export_dir artifact requires --force on compile --target
    src_csv = tmp_path / "src.csv"
    src_csv.write_text(
        "Address,RegisterType,Type,Name,Unit,Action\n10,Holding,U16,Voltage,V,4\n",
        encoding="utf-8",
    )
    exp_dir = tmp_path / "exports"
    exp_dir.mkdir()
    existing_art = exp_dir / "INV_ForceMfg_F1_ir_v3.json"
    existing_art.write_text('{"sentinel": true}', encoding="utf-8")
    out_csv_2 = tmp_path / "out2" / "INV_ForceMfg_F1.csv"

    with pytest.raises(SystemExit) as exc_force:
        cli_main(
            [
                "compile",
                str(src_csv),
                "--manufacturer",
                "ForceMfg",
                "--model",
                "F1",
                "-o",
                str(out_csv_2),
                "--target",
                "ir_json",
                "--export-dir",
                str(exp_dir),
            ]
        )
    assert exc_force.value.code == 1
    assert "--force" in capsys.readouterr().err
    assert existing_art.read_text(encoding="utf-8") == '{"sentinel": true}'
    assert not out_csv_2.exists()

    cli_main(
        [
            "compile",
            str(src_csv),
            "--manufacturer",
            "ForceMfg",
            "--model",
            "F1",
            "-o",
            str(out_csv_2),
            "--target",
            "ir_json",
            "--export-dir",
            str(exp_dir),
            "--force",
        ]
    )
    assert out_csv_2.is_file()
    assert "Voltage" in existing_art.read_text(encoding="utf-8")


def test_pyproject_declares_ocr_optional_dependency() -> None:
    import tomllib

    pyproject_path = Path(__file__).resolve().parents[1] / "pyproject.toml"
    data = tomllib.loads(pyproject_path.read_text(encoding="utf-8"))
    opt = data["project"]["optional-dependencies"]
    assert "ocr" in opt
    assert any(dep.startswith("pytesseract") for dep in opt["ocr"])


@pytest.mark.parametrize("dtype", ["U8", "I16_B", "U32_W", "F32_W"])
def test_mixed_classic_layout_keeps_split_in_compiler_and_backend(dtype: str) -> None:
    rows = [
        {"RegisterType": "3", "Address": "100", "Type": "U64_WB", "Name": "Energy"},
        {"RegisterType": "3", "Address": "104", "Type": dtype, "Name": "Status"},
    ]
    compiler = DefinitionCompiler()
    result = compiler.compile_rows(
        rows, CompileOptions(emit_classic_ini=True, auto_tag=False, verify_loopback=True)
    )
    assert result.success and result.ini_content
    assert result.ini_stats and result.ini_stats["split64_count"] == 1
    assert result.ini_skipped == []
    assert result.loopback and result.loopback["ini_signals_verified"] == 2
    assert not any(d.get("code") == "INI_FALLBACK_NO_SPLIT64" for d in result.diagnostics)
    assert ";Energy_LO;5;2;1;" in result.ini_content
    assert ";Energy_HI;5;2;3;" in result.ini_content
    exported = compiler.compile_rows(
        rows, CompileOptions(export_targets=("webdyn_classic",), auto_tag=False)
    )
    assert exported.success
    assert exported.exported_targets["webdyn_classic"].primary_text == result.ini_content


@pytest.mark.parametrize("dtype", ["U8_B", "I8_B", "U8_WB", "I8_WB", "F32_B"])
def test_unrepresentable_classic_swap_preserves_outputs(tmp_path: Path, dtype: str) -> None:
    output = tmp_path / "previous.ini"
    output.write_bytes(b"previous")
    rows = [{"RegisterType": "3", "Address": "104", "Type": dtype, "Name": "Status"}]
    with pytest.raises(ValueError, match="cannot represent"):
        DefinitionCompiler().compile_rows(rows, CompileOptions(auto_tag=False), output_ini=output)
    assert output.read_bytes() == b"previous"


def test_incomplete_classic_cannot_silently_drop_registers(tmp_path: Path) -> None:
    rows = [
        {"RegisterType": "3", "Address": "100", "Type": "U64", "Name": "Energy"},
        {"RegisterType": "3", "Address": "104", "Type": "U16", "Name": "Status"},
        {"RegisterType": "3", "Address": "105", "Type": "IP", "Name": "Address"},
    ]
    output = tmp_path / "previous.ini"
    output.write_bytes(b"previous")
    with pytest.raises(ValueError, match="incomplete"):
        DefinitionCompiler().compile_rows(rows, CompileOptions(auto_tag=False), output_ini=output)
    assert output.read_bytes() == b"previous"
    exported = DefinitionCompiler().compile_rows(
        rows, CompileOptions(auto_tag=False, export_targets=("webdyn_classic",))
    )
    assert not exported.success
    assert not exported.exported_targets["webdyn_classic"].artifacts
