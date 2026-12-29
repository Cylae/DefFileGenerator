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


@pytest.mark.parametrize("suffix", ["", "_W", "_B", "_WB"])
@pytest.mark.parametrize(
    ("kind", "val"),
    [
        ("U64", 0),
        ("U64", 1),
        ("U64", (1 << 31) - 1),
        ("U64", (1 << 32) - 1),
        ("U64", 1 << 32),
        ("U64", (1 << 63) - 1),
        ("U64", (1 << 64) - 1),
        ("I64", 0),
        ("I64", -1),
        ("I64", -(1 << 63)),
        ("I64", (1 << 63) - 1),
        ("F64", 0.0),
        ("F64", -128.125),
    ],
)
def test_overhaul_acc64_boundary_split_and_reassembly(
    suffix: str, kind: str, val: int | float
) -> None:
    import struct

    from DefFileGenerator.webdynsun_ini import (
        read_split_metadata,
        reassemble_split_value,
        render_webdynsun_ini_from_rows,
    )

    rows = [["1", "3", "100", kind + suffix, "", "Energy64", "", "1", "0", "Wh", "4"]]
    ini_text, skipped = render_webdynsun_ini_from_rows(rows, split_64bit=True)
    assert skipped == []
    splits = read_split_metadata(ini_text)
    assert len(splits) == 1
    meta = splits[0]

    fmt = {"U64": ">Q", "I64": ">q", "F64": ">d"}[kind]
    packed = struct.pack(fmt, val)
    words = [packed[i : i + 2] for i in range(0, 8, 2)]
    if "W" in suffix:
        words.reverse()
    if "B" in suffix:
        words = [w[::-1] for w in words]
    wire = b"".join(words)
    first, second = ("LO", "HI") if "_W" in suffix else ("HI", "LO")
    halves = {
        f"Energy64_{first}": int.from_bytes(wire[:4], "big"),
        f"Energy64_{second}": int.from_bytes(wire[4:], "big"),
    }
    assert reassemble_split_value(meta, halves) == val


def test_overhaul_classic_ini_rejects_swaps_and_neutralizes_braces() -> None:
    from DefFileGenerator.core.backends.base import BackendRegistry
    from DefFileGenerator.core.ir import ir_from_extracted_rows
    from DefFileGenerator.webdynsun_ini import render_webdynsun_ini_from_rows

    for bad_type in ("U32_WB", "F32_WB", "FLOAT32_WB"):
        ir = ir_from_extracted_rows(
            [{"RegisterType": "3", "Address": "10", "Type": bad_type, "Name": "P", "Action": "4"}]
        )
        res = BackendRegistry.default().export(ir, "webdyn_classic")
        assert res.success is False

        with pytest.raises(ValueError, match="byte swaps"):
            DefinitionCompiler().compile_rows(
                [
                    {
                        "RegisterType": "3",
                        "Address": "10",
                        "Type": bad_type,
                        "Name": "P",
                        "Action": "4",
                    }
                ],
                CompileOptions(emit_classic_ini=True, ini_split_64bit=False),
            )

    ini_text, skipped = render_webdynsun_ini_from_rows(
        [["1", "3", "10", "U16", "", "[sec] Bad } { Name", "", "1", "0", "W", "4"]]
    )
    assert skipped == []
    assert "Bad ) ( Name" in ini_text
    assert "\n1;1;[sec]" not in ini_text


def test_overhaul_discovery_endianness_overlap_and_bit_slices() -> None:
    from DefFileGenerator.discovery.definition_exporter import DefinitionExporter
    from DefFileGenerator.discovery.models import (
        CanonicalEquipmentModel,
        CanonicalRegisterRecord,
        Endianness,
        IdentityCandidate,
        RegisterDataType,
        ValidationStatus,
    )
    from DefFileGenerator.discovery.register_normalizer import ExtractedTable, RegisterNormalizer
    from DefFileGenerator.discovery.semantic_validator import SemanticValidator

    model = CanonicalEquipmentModel(
        manufacturer="Solar",
        model="X1",
        registers=[
            CanonicalRegisterRecord(
                id="r1",
                name="FloatDCBA",
                address=100,
                data_type=RegisterDataType.FLOAT32,
                register_count=2,
                endianness=Endianness.MID_LITTLE_ENDIAN,
            ),
            CanonicalRegisterRecord(
                id="r2",
                name="U16ByteSwap",
                address=102,
                data_type=RegisterDataType.U16,
                register_count=1,
                endianness=Endianness.MID_BIG_ENDIAN,
            ),
        ],
    )
    csv_out = DefinitionExporter().export(model)
    assert ";100;F32_WB;" in csv_out
    assert ";102;U16_B;" in csv_out

    # SemanticValidator bit-slice interval overlap vs disjointness
    disjoint_model = CanonicalEquipmentModel(
        manufacturer="Solar",
        model="BitOK",
        registers=[
            CanonicalRegisterRecord(
                id="b1",
                name="Bits0_3",
                address=10,
                data_type=RegisterDataType.BITFIELD16,
                bit_allocations={"bit_offset": 0, "bit_width": 4},
            ),
            CanonicalRegisterRecord(
                id="b2",
                name="Bits4_7",
                address=10,
                data_type=RegisterDataType.BITFIELD16,
                bit_allocations={"bit_offset": 4, "bit_width": 4},
            ),
        ],
    )
    assert SemanticValidator().validate(disjoint_model).status == ValidationStatus.VALIDATED_OFFLINE

    overlap_model = CanonicalEquipmentModel(
        manufacturer="Solar",
        model="BitOverlap",
        registers=[
            CanonicalRegisterRecord(
                id="b1",
                name="Bits0_7",
                address=10,
                data_type=RegisterDataType.BITFIELD16,
                bit_allocations={"bit_offset": 0, "bit_width": 8},
            ),
            CanonicalRegisterRecord(
                id="b2",
                name="Bits4_5",
                address=10,
                data_type=RegisterDataType.BITFIELD16,
                bit_allocations={"bit_offset": 4, "bit_width": 2},
            ),
        ],
    )
    assert SemanticValidator().validate(overlap_model).status == ValidationStatus.FAILED_VALIDATION

    # RegisterNormalizer: 65535 overflow & multi-word overlap quarantined
    tbl = ExtractedTable(
        source_format="csv",
        headers=["Address", "Name", "Type"],
        rows=[
            ["100", "RegA", "U32"],
            ["101", "RegB_Overlap", "U16"],
            ["65535", "RegC_Overflow", "U32"],
        ],
    )
    norm = RegisterNormalizer().normalize(
        [tbl],
        IdentityCandidate(manufacturer="Solar", model_family="X", exact_model="X1"),
        "sha",
        "doc",
    )
    assert len(norm.registers) == 1
    assert len(norm.unresolved_rows) == 2


def test_overhaul_ir_quarantine_determinism_and_backends(tmp_path: Path) -> None:
    from DefFileGenerator.core.backends.mbpoll import render_mbpoll_script
    from DefFileGenerator.core.backends.telegraf import render_telegraf_toml
    from DefFileGenerator.core.ir import IRModel, ir_from_extracted_rows
    from DefFileGenerator.sunspec.constants import SunSpecProfileGeneration, SunSpecTopology
    from DefFileGenerator.sunspec.evaluator import SunSpecGenerationTarget
    from DefFileGenerator.sunspec.generator import SunSpecDefinitionGenerator

    ir = ir_from_extracted_rows(
        [
            {"Address": "10", "Name": "BadType", "Type": "BOGUS_XYZ_999"},
            {"Address": "11", "Name": "BadFC", "Type": "U16", "RegisterType": "99"},
            {"Address": "12", "Name": "MacAddr", "Type": "MAC"},
        ]
    )
    assert len(ir.registers) == 1
    assert len(ir.unresolved_rows) == 2

    m1 = IRModel(manufacturer="A", model="B", metadata={"z": 1, "a": 2})
    m2 = IRModel(manufacturer="A", model="B", metadata={"a": 2, "z": 1})
    assert m1.to_json() == m2.to_json()

    with pytest.raises(ValueError, match="leading '-'"):
        render_mbpoll_script(ir, host="-o /tmp/pwned")

    toml_txt = render_telegraf_toml(ir)
    assert 'data_type = "STRING"' in toml_txt

    target = SunSpecGenerationTarget(
        manufacturer="ACME",
        model_name='"Pro" 100',
        prefix="INV",
        profile=SunSpecProfileGeneration.LEGACY,
        topology=SunSpecTopology.THREE_PHASE,
        base_address=40000,
        model_ids=[1, 103],
        common_model_length=65,
    )
    res = SunSpecDefinitionGenerator().generate(target, output_dir=tmp_path, force_overwrite=True)
    assert res.is_valid is True


def test_overhaul_parser_dos_web_security_and_no_runtime_mock(tmp_path: Path) -> None:
    import ast

    from DefFileGenerator.discovery.document_extractor import DocumentExtractor
    from DefFileGenerator.extractor import Extractor
    from web.app import app

    # 1. YAML billion-laughs alias bomb
    bomb_yaml = tmp_path / "bomb.yaml"
    bomb_lines = ["a: &a [1, 1, 1, 1]"]
    prev = "a"
    for idx in range(1, 80):
        cur = f"b{idx}"
        bomb_lines.append(f"{cur}: &{cur} [*{prev}, *{prev}, *{prev}, *{prev}]")
        prev = cur
    bomb_yaml.write_text("\n".join(bomb_lines), encoding="utf-8")
    with pytest.raises(ExtractionError, match="YAML alias limit"):
        list(Extractor().extract_file(str(bomb_yaml)))

    # 2. SunSpec nested group blowup
    blowup_json = tmp_path / "blowup.json"
    blowup_json.write_text(
        '{"id": 701, "group": {"name": "root", "points": [{"name": "ID", "type": "uint16", "offset": 0}], '
        '"groups": [{"name": "g1", "count": 250, "groups": [{"name": "g2", "count": 250, '
        '"points": [{"name": "P", "type": "uint16", "offset": 1}]}]}]}}',
        encoding="utf-8",
    )
    with pytest.raises(ExtractionError, match="maximum of"):
        [list(t) for t in Extractor().extract_file(str(blowup_json))]

    # 3. Discovery HTML colspan bomb & CSV NUL rejection
    de = DocumentExtractor()
    assert (
        de._extract_html(b"<table><tr><th>A</th></tr><tr><td colspan='9999'>1</td></tr></table>")
        == []
    )
    assert de._extract_csv(b"Address,Name\n10,Bad\x00Power\n") == []

    # 4. Web batch upload >20 files rejected at route layer & cross-origin POST -> 403
    client = TestClient(app)
    resp_csrf = client.post(
        "/api/lab/simulate",
        json={"csv_content": "Modbus;Inverter;A;B;;;;;;;\r\n1;3;0;U16;;P;;1;0;W;4\r\n"},
        headers={"Origin": "https://evil.example", "Sec-Fetch-Site": "cross-site"},
    )
    assert resp_csrf.status_code == 403

    files = [
        ("files", (f"f{i}.csv", b"Address,Name,Type\n10,P,U16\n", "text/csv")) for i in range(21)
    ]
    resp_batch = client.post("/api/convert/batch", files=files)
    assert resp_batch.status_code == 413

    # 5. Zero unittest.mock imports in production runtime packages
    repo_root = Path(__file__).resolve().parents[1]
    for pkg in ("DefFileGenerator", "web"):
        for py_file in (repo_root / pkg).rglob("*.py"):
            tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
            for node in ast.walk(tree):
                if isinstance(node, ast.Import):
                    assert not any(a.name.startswith("unittest") for a in node.names), py_file
                elif isinstance(node, ast.ImportFrom) and node.module:
                    assert not node.module.startswith("unittest"), py_file

    # 6. Workflow injection scanner catches ${{ github.ref }}
    from scripts import dev_actions

    issues = dev_actions._audit_github_workflow_contents(
        {
            ".github/workflows/bad.yml": (
                "name: Bad\npermissions:\n  contents: read\njobs:\n  j:\n    runs-on: ubuntu-latest\n"
                '    steps:\n      - run: echo "${{ github.ref }}"\n'
            )
        }
    )
    assert any("unsafe untrusted GitHub expression" in iss for iss in issues)
