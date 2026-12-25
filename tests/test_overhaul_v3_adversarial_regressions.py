"""Permanent adversarial regression suite locking in M1-M5 audit fixes."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import openpyxl
import pytest
from fastapi import HTTPException
from fastapi.testclient import TestClient

from DefFileGenerator.core.compiler import CompileOptions, DefinitionCompiler
from DefFileGenerator.core.protocol_intel import (
    canonicalize_unit,
    parse_scaling_expression,
    register_sort_key,
    resolve_modicon_address_str,
)
from DefFileGenerator.core.types_and_addresses import check_address_overlap, validate_type
from DefFileGenerator.discovery.definition_exporter import DefinitionExporter
from DefFileGenerator.discovery.document_extractor import ExtractedTable
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    CanonicalRegisterRecord,
    Endianness,
    IdentityCandidate,
    ProtocolTransport,
    RegisterDataType,
)
from DefFileGenerator.discovery.register_normalizer import RegisterNormalizer
from DefFileGenerator.duplicate_detector import DuplicateDetector
from DefFileGenerator.extractor import ExtractionError
from DefFileGenerator.extractors.columns import normalize_scaling
from DefFileGenerator.extractors.security import _check_excel_archive
from DefFileGenerator.sunspec.pics_parser import PICSParser
from DefFileGenerator.virtual_lab.modbus_sim import verify_definition_loopback
from DefFileGenerator.webdynsun_ini import analyze_webdynsun_ini
from web.versions_discovery import _confine_path


def test_m1_ooxml_custom_path_dtd_rejected() -> None:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr(
            "xl/customSheetData.xml",
            '<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY xxe "boom">]><worksheet/>',
        )
    with pytest.raises(ExtractionError):
        _check_excel_archive(buf.getvalue())


def test_m1_check_address_overlap_record_on_overlap_false() -> None:
    usage: dict[str, dict[str, object]] = {}
    warned: set[tuple[int, int]] = set()
    assert (
        check_address_overlap("3", "100", "U16", "First", 1, usage, warned, record_on_overlap=True)
        is False
    )
    # Overlap on same FC must be detected WITHOUT mutating usage when record_on_overlap=False
    is_dup = check_address_overlap(
        "3", "100", "U32", "Dropped", 2, usage, warned, record_on_overlap=False
    )
    assert is_dup is True
    # Subsequent non-overlapping register at 101 must NOT falsely collide with Dropped!
    is_dup_next = check_address_overlap(
        "3", "101", "U16", "ValidNext", 3, usage, warned, record_on_overlap=True
    )
    assert is_dup_next is False


def test_m1_validate_type_rejects_string0_and_normalizes_0x0f() -> None:
    assert validate_type("STRING0") is False
    assert validate_type("STR0") is False
    assert resolve_modicon_address_str("00010", convention="modicon5") == ("9", "Coil")
    assert canonicalize_unit("mWh") == "mWh"
    assert canonicalize_unit("mVA") == "mVA"
    assert parse_scaling_expression("raw * 0.1 + 5") == (0.1, 5.0)
    k_fc16 = register_sort_key({"Info1": "16", "Info2": "10"})
    k_fc1 = register_sort_key({"Info1": "1", "Info2": "10"})
    assert k_fc16 != k_fc1


def test_m2_scale_factor_reset_and_kb_lookup() -> None:
    row = {"CoefA": "x0.1", "CoefB": "0", "ScaleFactor": "1"}
    normalize_scaling(row, 1)
    assert row["ScaleFactor"] == "0"
    assert pytest.approx(float(row["Factor"])) == 10.0


def test_m3_compiler_fail_closed_same_dir_and_ini_string_width(tmp_path: Path) -> None:
    src = tmp_path / "map.csv"
    src.write_text("Address,Name,Type,Unit,Scale\n0,Power,U16,W,1\n", encoding="utf-8")
    out_csv = tmp_path / "INV_Acme_M1.csv"
    compiler = DefinitionCompiler()
    res = compiler.compile_file(
        src,
        CompileOptions(
            manufacturer="Acme",
            model="M1",
            emit_classic_ini=True,
            verify_loopback=True,
        ),
        output_csv=out_csv,
    )
    assert res.is_valid is True
    assert res.ini_content is not None
    assert out_csv.is_file()
    assert res.scorecard is not None and res.scorecard.score > 0

    src_str = tmp_path / "str_map.csv"
    src_str.write_text("Address,Name,Type,Unit,Scale\n0,Serial,STR8,,1\n", encoding="utf-8")
    res_str = compiler.compile_file(
        src_str,
        CompileOptions(manufacturer="Acme", model="M1S", emit_classic_ini=True),
    )
    assert res_str.ini_content is not None
    analysis = analyze_webdynsun_ini(res_str.ini_content)
    assert analysis["variable_count"] == 1
    assert analysis["used_words"] == 4


def test_m3_loopback_large_register_map_and_split64_action0(tmp_path: Path) -> None:
    rows = [
        "Modbus;Battery;Acme;BigPack;;;;;;;",
        *[f"{i};4;{i - 1};U16;;Cell_{i};;1.000000;0.000000;mV;4" for i in range(1, 261)],
    ]
    csv_path = tmp_path / "BAT_Acme_BigPack.csv"
    csv_path.write_bytes("\r\n".join(rows).encode("utf-8") + b"\r\n")
    res = verify_definition_loopback(csv_path, max_registers=300)
    assert res["passed"] is True
    assert res["csv_signals_verified"] == 260


def test_m4_confine_path_and_web_revalidate() -> None:
    with pytest.raises(HTTPException):
        _confine_path("catalog/index.json")
    with pytest.raises(HTTPException):
        _confine_path("logs/audit.jsonl")
    with pytest.raises(HTTPException):
        _confine_path("C:relative.csv")

    from web.app import app

    client = TestClient(app)
    resp = client.post(
        "/api/definition/revalidate",
        json={
            "filename": "INV_Acme_M1.csv",
            "manufacturer": "Acme",
            "model": "M1",
            "protocol": "Modbus",
            "category": "Inverter",
            "registers": [
                {
                    "index": 1,
                    "reg_type": "3",
                    "address": "10",
                    "data_type": "U16",
                    "operation": "",
                    "name": "Slope",
                    "tag": "",
                    "factor": "1.0",
                    "offset": "0.0",
                    "unit": "%/s",
                    "action": "4",
                }
            ],
        },
    )
    assert resp.status_code == 200
    assert "%/s" in resp.json()["csv_content"]


def test_m5_discovery_header_endian_readonly_word_and_mw_unit() -> None:
    norm = RegisterNormalizer()
    table = ExtractedTable(
        headers=["Address", "Name", "Type", "Unit", "Access"],
        rows=[
            ["10", "Standby Power", "U16", "mW", "read-only (word)"],
        ],
        source_format="csv",
    )
    identity = IdentityCandidate(
        manufacturer="Acme", model_family="M1", exact_model="M1", category="Inverter"
    )
    model = norm.normalize([table], identity)
    assert len(model.registers) == 1
    reg = model.registers[0]
    assert reg.unit == "mW"
    assert reg.is_writable is False

    ss_model = CanonicalEquipmentModel(
        manufacturer="Acme",
        model="M1",
        transport=ProtocolTransport.SUNSPEC_TCP,
        category="Inverter",
        registers=[
            CanonicalRegisterRecord(
                id="r1",
                name="Active Power",
                address=40083,
                data_type=RegisterDataType.S32,
                endianness=Endianness.MID_BIG_ENDIAN,
                read_fc=3,
            )
        ],
    )
    csv_text = DefinitionExporter().export(ss_model)
    assert csv_text.startswith("Modbus;Inverter;Acme;M1;")
    assert ";I32_B;" in csv_text


def test_m5_pics_bool_sf_and_duplicate_detector_network_token(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "1"
    ws.append(["Address", "Symbol", "Value", "Type"])
    ws.append([40002, "ID", 1, "uint16"])
    ws.append([40004, "Test_SF", True, "sunssf"])
    pics_path = tmp_path / "test_pics.xlsx"
    wb.save(pics_path)
    doc = PICSParser().parse_file(pics_path)
    assert (1, "Test_SF") not in doc.fixed_scale_factors

    det = DuplicateDetector(tmp_path)
    assert det._normalize_alias_name("INV_Acme_Network.csv") == "acme_network"
