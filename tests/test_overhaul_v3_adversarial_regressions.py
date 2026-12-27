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
    from DefFileGenerator.extractor import Extractor

    row = {"Factor": "x0.1", "ScaleFactor": "1"}
    normalize_scaling(row, 1)
    assert row["ScaleFactor"] == "0"
    assert pytest.approx(float(row["Factor"])) == 0.1

    mapped = list(
        Extractor().map_and_clean(
            [iter([{"Name": "Active Power", "Address": "0", "Type": "U16", "Unit": "W"}])],
            canonical_tags=True,
        )
    )
    assert mapped and mapped[0]["Tag"] == "P_AC"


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


def test_m7_compiler_preserves_crlf_and_non_utf8_encodings(tmp_path: Path) -> None:
    from DefFileGenerator.production_governor import verify_file_pillars
    from DefFileGenerator.webdynsun_ini import verify_webdynsun_ini

    src = tmp_path / "map.csv"
    src.write_text(
        "Address,Name,Type,Unit,Scale\n0,Température,U16,degC,0.1\n",
        encoding="utf-8",
    )
    out_csv = tmp_path / "INV_Acme_M7.csv"
    out_ini = tmp_path / "INV_Acme_M7.ini"
    res = DefinitionCompiler().compile_file(
        src,
        CompileOptions(
            manufacturer="Acme",
            model="M7",
            emit_classic_ini=True,
            auto_tag=True,
            strict_validation=True,
        ),
        output_csv=out_csv,
        output_ini=out_ini,
    )
    assert res.success is True
    assert "\r\n" in res.csv_content
    assert res.ini_content is not None and "\r\n" in res.ini_content
    ok_csv, csv_issues = verify_file_pillars(out_csv, strict_crlf=True)
    assert ok_csv, csv_issues
    ok_ini, ini_issues = verify_webdynsun_ini(out_ini)
    assert ok_ini, ini_issues

    for enc in ("windows-1252", "utf-16"):
        enc_csv = tmp_path / f"INV_Acme_{enc}.csv"
        res_enc = DefinitionCompiler().compile_file(
            src,
            CompileOptions(
                manufacturer="Acme",
                model="M7Enc",
                encoding=enc,
                auto_tag=False,
                strict_validation=False,
            ),
            output_csv=enc_csv,
        )
        assert res_enc.is_valid is True
        assert enc_csv.is_file()


def test_m7_validator_streaming_utf8_and_large_cp1252(tmp_path: Path) -> None:
    from DefFileGenerator.core.validator import _detect_csv_encoding, validate_csv_detailed

    # UTF-8 2-byte degree sign straddling byte 65535..65536
    prefix = "Modbus;Inverter;Acme;M7;;;;;;;\r\n1;3;0;U16;;"
    pad_len = 65535 - len(prefix.encode("utf-8"))
    csv_utf8 = tmp_path / "boundary_utf8.csv"
    csv_utf8.write_bytes(
        prefix.encode("utf-8") + (b"A" * pad_len) + "°C;;1.000000;0.000000;°C;4\r\n".encode()
    )
    enc, err = _detect_csv_encoding(str(csv_utf8), strict=False)
    assert err is None
    assert enc == "utf-8"

    # Windows-1252 high byte after byte 65536
    cp_rows = [
        b"Modbus;Inverter;Acme;M7;;;;;;;\r\n",
        *[
            f"{i};3;{i - 1};U16;;Signal_{i};;1.000000;0.000000;V;4\r\n".encode("ascii")
            for i in range(1, 1600)
        ],
        "1600;3;1599;U16;;Temp;;1.000000;0.000000;°C;4\r\n".encode("windows-1252"),
    ]
    csv_cp = tmp_path / "large_cp1252.csv"
    csv_cp.write_bytes(b"".join(cp_rows))
    enc_cp, err_cp = _detect_csv_encoding(str(csv_cp), strict=False)
    assert err_cp is None
    assert enc_cp == "windows-1252"
    rep = validate_csv_detailed(str(csv_cp), strict=False)
    assert rep.is_valid is True


@pytest.mark.parametrize(
    "member_name",
    ["[Content_Types].xml", "docProps/core.xml", "customXml/item1.xml", "workbook.xml"],
)
def test_m7_ooxml_rejects_dtd_in_all_xml_parts(member_name: str) -> None:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr(
            member_name,
            '<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY xxe "boom">]><root/>',
        )
    with pytest.raises(ExtractionError):
        _check_excel_archive(buf.getvalue())


def test_m7_cors_allowlist_and_alphabetic_register_types(monkeypatch: pytest.MonkeyPatch) -> None:
    from DefFileGenerator.extractor import Extractor
    from web.app import app

    monkeypatch.setenv("DEFFILEGEN_CORS_ORIGINS", "https://trusted.example.com")
    client = TestClient(app)
    resp = client.post(
        "/api/discovery/lookup",
        json={"query": ""},
        headers={
            "Origin": "https://trusted.example.com",
            "Sec-Fetch-Site": "cross-site",
        },
    )
    assert resp.status_code != 403

    for tok in ("ac", "dc", "dead"):
        mapped = list(
            Extractor().map_and_clean(
                [iter([{"Name": "Power", "Address": "10", "Type": "U16", "RegisterType": tok}])]
            )
        )
        assert len(mapped) == 1


def test_m7_mutation_audit_collects_mutants_for_all_targets() -> None:
    from scripts.mutation_audit import TARGET_FUNCTIONS, _collect_mutants

    for rel_file, funcs in TARGET_FUNCTIONS.items():
        mutants = _collect_mutants(rel_file, funcs)
        assert len(mutants) > 0, f"No mutants collected for {rel_file}"


@pytest.mark.parametrize("scale", ["NaN", "Infinity", "True"])
def test_gain_expression_never_masks_invalid_scale(tmp_path: Path, scale: str) -> None:
    src = tmp_path / "scaling.csv"
    src.write_text(
        f"Address,Name,Type,Gain,ScaleFactor\n10,Current,U16,x0.1,{scale}\n",
        encoding="utf-8",
    )
    out = tmp_path / "out.csv"
    out.write_bytes(b"previous")
    with pytest.raises(ExtractionError, match="Invalid ScaleFactor"):
        DefinitionCompiler().compile_file(src, CompileOptions(), output_csv=out)
    assert out.read_bytes() == b"previous"
