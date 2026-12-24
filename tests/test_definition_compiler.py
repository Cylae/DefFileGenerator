"""Tests for DefinitionCompiler, QualityScorecard, and closed-loop Modbus loopback verifier."""

from __future__ import annotations

import csv
from pathlib import Path

import openpyxl
import pytest

from DefFileGenerator.core.compiler import CompileOptions, DefinitionCompiler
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
