"""
Comprehensive End-to-End (E2E) and Adversarial Regression Test Suite.

Covers:
  1. Complete E2E pipelines (CSV/Excel/JSON/XML -> extraction -> normalization ->
     strict validation -> WebdynSunPM CSV + WebdynSun .ini -> verify_file_pillars +
     verify_webdynsun_ini).
  2. Boundary Modbus addresses (0, 65535, 65536, 65535 U32 overflow, STRING 65530_20
     overflow, malformed STRING "40001_abc").
  3. CSV formula injection payloads (=CMD|..., +1+1, -@SUM, ;injected;col, multiline \r\n)
     across Generator, SunSpecDefinitionGenerator, and /api/definition/revalidate.
  4. Encoding quirks (UTF-8 BOM input, CP1252 degree symbols, French accents NFKD
     normalization, strict UTF-8 without BOM + CRLF output).
  5. Cross-platform path handling (/ vs \\, traversal ../evil).
  6. SunSpec PICS evaluation & generation across SplitPhase, ThreePhaseDelta, Storage,
     and Discovery WorkflowOrchestrator URL extension handling.
"""

from __future__ import annotations

import asyncio
import csv
import io
import json
import os
from pathlib import Path
from unittest.mock import AsyncMock, patch

import pytest
from fastapi.testclient import TestClient
from openpyxl import Workbook

from DefFileGenerator.def_gen import (
    CSVHeaderConfig,
    Generator,
    GeneratorConfig,
    run_generator,
)
from DefFileGenerator.discovery.models import (
    DocumentCandidate,
    FetchOutcome,
    FetchResult,
    IdentityCandidate,
    ValidationStatus,
)
from DefFileGenerator.discovery.orchestrator import WorkflowOrchestrator
from DefFileGenerator.extractor import Extractor
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.sunspec.constants import (
    SunSpecProfileGeneration,
    SunSpecTopology,
)
from DefFileGenerator.sunspec.evaluator import (
    SunSpecGenerationTarget,
    SunSpecRelevanceEvaluator,
)
from DefFileGenerator.sunspec.generator import SunSpecDefinitionGenerator
from DefFileGenerator.sunspec.pics_parser import PICSDocument, PICSModel
from DefFileGenerator.webdynsun_ini import (
    convert_sunpm_csv_to_webdynsun_ini,
    verify_webdynsun_ini,
)
from web.app import app


def _assert_strict_utf8_no_bom_crlf(raw: bytes) -> None:
    """Verify strict UTF-8 without BOM and CRLF-only line endings."""
    assert not raw.startswith(b"\xef\xbb\xbf"), "Output must not contain UTF-8 BOM"
    raw.decode("utf-8")
    assert b"\r\n" in raw, "Output must use CRLF line endings"
    assert b"\r\r\n" not in raw, "Output must not contain double CR"
    assert b"\n" not in raw.replace(b"\r\n", b""), "Output must not contain bare LF"
    assert b"\r" not in raw.replace(b"\r\n", b""), "Output must not contain bare CR"


def _run_e2e_from_extracted(
    extractor: Extractor,
    raw_tables,
    out_dir: Path,
    csv_filename: str = "INV_E2E_TestModel.csv",
) -> tuple[Path, Path]:
    """Normalize extracted tables, write WebdynSunPM CSV, validate, and emit .ini."""
    cleaned = list(extractor.map_and_clean(raw_tables))
    assert len(cleaned) >= 2

    out_csv = out_dir / csv_filename
    gen = Generator()
    processed = list(gen.process_rows(cleaned))
    hdr = CSVHeaderConfig(
        manufacturer="E2E",
        model="TestModel",
        protocol="Modbus",
        category="Inverter",
    )
    assert gen.write_output_csv(str(out_csv), processed, config=hdr, validation_strict=True)

    _assert_strict_utf8_no_bom_crlf(out_csv.read_bytes())

    report = gen.validate_csv_detailed(str(out_csv), strict=True)
    assert report.is_valid, f"Strict validation failed: {report.issues}"

    ok_pillars, pillar_issues = verify_file_pillars(out_csv, strict_crlf=True)
    assert ok_pillars, f"Pillar check failed: {pillar_issues}"

    out_ini = out_csv.with_suffix(".ini")
    ok_conv, skipped = convert_sunpm_csv_to_webdynsun_ini(out_csv, out_ini)
    assert ok_conv
    assert skipped == []
    _assert_strict_utf8_no_bom_crlf(out_ini.read_bytes())

    ok_ini, ini_issues = verify_webdynsun_ini(out_ini)
    assert ok_ini, f"INI verification failed: {ini_issues}"

    return out_csv, out_ini


# ==============================================================================
# 1. COMPLETE E2E PIPELINES (CSV, EXCEL, JSON, XML -> CSV + INI)
# ==============================================================================
class TestE2EMultiFormatPipelines:
    """Verifies complete extraction -> generation -> strict certification -> INI export."""

    def test_e2e_csv_pipeline(self, tmp_path: Path) -> None:
        src = tmp_path / "source.csv"
        src.write_text(
            "Address,Name,Type,Factor,Unit,RegisterType,Action\n"
            "40001,Grid Voltage,U16,0.1,V,Holding,R\n"
            "40002,Active Power,I32,1,W,Holding,R\n"
            "40010,Power Limit,U16,1,%,Holding,RW\n",
            encoding="utf-8",
        )
        ext = Extractor()
        out_csv, out_ini = _run_e2e_from_extracted(ext, ext.extract_from_csv(str(src)), tmp_path)
        assert out_csv.is_file()
        assert out_ini.is_file()

    def test_e2e_excel_pipeline(self, tmp_path: Path) -> None:
        src = tmp_path / "source.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "ModbusMap"
        ws.append(["Address", "Name", "Type", "Factor", "Unit", "Action"])
        ws.append(["30001", "DC Voltage", "U16", "0.1", "V", "RO"])
        ws.append(["30002", "DC Current", "I16", "0.01", "A", "RO"])
        ws.append(["40100", "Remote Enable", "U16", "1", "", "RW"])
        wb.save(src)

        ext = Extractor()
        out_csv, out_ini = _run_e2e_from_extracted(ext, ext.extract_from_excel(str(src)), tmp_path)
        assert out_csv.is_file()
        assert out_ini.is_file()

    def test_e2e_json_pipeline(self, tmp_path: Path) -> None:
        src = tmp_path / "source.json"
        payload = {
            "holding_registers": [
                {
                    "address": "40001",
                    "name": "Active Power",
                    "data_type": "I32",
                    "scale_factor": 1,
                    "units": "W",
                    "access": "R",
                },
                {
                    "address": "40003",
                    "name": "Frequency",
                    "data_type": "U16",
                    "scale_factor": 0.01,
                    "units": "Hz",
                    "access": "R",
                },
            ],
            "input_registers": [
                {
                    "address": "30001",
                    "name": "Ambient Temp",
                    "data_type": "I16",
                    "scale_factor": 0.1,
                    "units": "C",
                    "access": "R",
                }
            ],
        }
        src.write_text(json.dumps(payload), encoding="utf-8")

        ext = Extractor()
        out_csv, out_ini = _run_e2e_from_extracted(ext, ext.extract_from_json(str(src)), tmp_path)
        assert out_csv.is_file()
        assert out_ini.is_file()

    def test_e2e_xml_pipeline(self, tmp_path: Path) -> None:
        src = tmp_path / "source.xml"
        src.write_text(
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            "<registers>\n"
            "  <register>\n"
            "    <Address>40001</Address>\n"
            "    <Name>Line Voltage</Name>\n"
            "    <Type>U16</Type>\n"
            "    <Factor>0.1</Factor>\n"
            "    <Unit>V</Unit>\n"
            "    <Action>R</Action>\n"
            "  </register>\n"
            "  <register>\n"
            "    <Address>40002</Address>\n"
            "    <Name>Line Current</Name>\n"
            "    <Type>U16</Type>\n"
            "    <Factor>0.01</Factor>\n"
            "    <Unit>A</Unit>\n"
            "    <Action>R</Action>\n"
            "  </register>\n"
            "</registers>\n",
            encoding="utf-8",
        )

        ext = Extractor()
        out_csv, out_ini = _run_e2e_from_extracted(ext, ext.extract_from_xml(str(src)), tmp_path)
        assert out_csv.is_file()
        assert out_ini.is_file()


# ==============================================================================
# 2. ADVERSARIAL BOUNDARY MODBUS ADDRESSES
# ==============================================================================
class TestBoundaryModbusAddresses:
    """Verifies strict Modbus address boundary and span checks."""

    @pytest.mark.parametrize(
        "address,dtype,expected",
        [
            ("0", "U16", True),
            ("65535", "U16", True),
            ("65536", "U16", False),
            ("65535", "U32", False),
            ("65530_20", "STRING", False),
            ("65526_20", "STRING", True),
            ("40001_abc", "STRING", False),
            ("-1", "U16", False),
        ],
    )
    def test_validate_address_boundaries(self, address: str, dtype: str, expected: bool) -> None:
        assert Generator.validate_address(address, dtype, strict=True) is expected

    def test_run_generator_rejects_out_of_bounds_in_strict_mode(self, tmp_path: Path) -> None:
        out = tmp_path / "INV_Bound_Test.csv"
        rows = [
            {"Address": "65535", "Name": "OverflowU32", "Type": "U32"},
        ]
        cfg = GeneratorConfig(
            output=str(out),
            manufacturer="Bound",
            model="Test",
            strict_validation=True,
        )
        assert run_generator(cfg, input_data=rows) is False
        assert not out.exists()


# ==============================================================================
# 3. CSV FORMULA INJECTION PAYLOADS
# ==============================================================================
class TestCSVFormulaInjectionHardening:
    """Verifies DDE/CSV formula neutralization across Generator, SunSpec, and Web API."""

    PAYLOADS = [
        "=CMD|' /C calc'!A0",
        "+1+1",
        "-@SUM(1+1)",
        ";injected;col",
        "Line1\r\nLine2",
    ]

    def test_generator_neutralizes_formula_payloads(self, tmp_path: Path) -> None:
        out = tmp_path / "INV_Sec_Injection.csv"
        gen = Generator()
        raw_rows = [
            {
                "Name": payload,
                "Tag": f"tag_{idx}",
                "RegisterType": "3",
                "Address": str(40001 + idx),
                "Type": "U16",
                "Unit": payload,
                "Action": "4",
            }
            for idx, payload in enumerate(self.PAYLOADS)
        ]
        processed = list(gen.process_rows(raw_rows))
        hdr = CSVHeaderConfig(
            manufacturer="=CMD|' /C calc'!A0",
            model="Model;injected\r\nX",
            protocol="Modbus",
            category="Inverter",
        )
        assert gen.write_output_csv(str(out), processed, config=hdr, validation_strict=True)

        raw_text = out.read_text(encoding="utf-8")
        parsed_rows = list(csv.reader(io.StringIO(raw_text), delimiter=";"))
        assert len(parsed_rows) == 1 + len(self.PAYLOADS)
        for row in parsed_rows:
            assert len(row) == 11

        assert parsed_rows[0][2].startswith("'")
        assert "\r" not in parsed_rows[0][3] and "\n" not in parsed_rows[0][3]

        # Formula triggers on register Name and Unit must be neutralized with leading apostrophe
        for idx, payload in enumerate(self.PAYLOADS, start=1):
            name_cell = parsed_rows[idx][5]
            unit_cell = parsed_rows[idx][9]
            assert "\r" not in name_cell and "\n" not in name_cell
            assert "\r" not in unit_cell and "\n" not in unit_cell
            if payload[0] in ("=", "+", "-"):
                assert name_cell.startswith("'"), f"Unneutralized name cell: {name_cell!r}"
                assert unit_cell.startswith("'"), f"Unneutralized unit cell: {unit_cell!r}"

    def test_sunspec_generator_neutralizes_formula_payloads(self, tmp_path: Path) -> None:
        generator = SunSpecDefinitionGenerator()
        target = SunSpecGenerationTarget(
            prefix="INV",
            manufacturer="=CMD|' /C calc'!A0",
            model_name="+1+1;-@SUM\r\nEvil",
            profile=SunSpecProfileGeneration.LEGACY,
            topology=SunSpecTopology.SINGLE_PHASE,
            model_ids=[1, 101],
            output_filename="INV_SunSpec_Injection.csv",
        )
        res = generator.generate(target, output_dir=tmp_path, force_overwrite=True)
        raw_text = res.output_path.read_text(encoding="utf-8")
        parsed_rows = list(csv.reader(io.StringIO(raw_text), delimiter=";"))

        # Header must remain single-line and 11 columns even with semicolon & CRLF payloads
        header = parsed_rows[0]
        assert len(header) == 11
        assert header[2].startswith("'"), f"SunSpec manufacturer not neutralized: {header[2]!r}"
        assert "\r" not in header[3] and "\n" not in header[3]
        assert header[3].startswith("'"), f"SunSpec model not neutralized: {header[3]!r}"

    def test_api_definition_revalidate_neutralizes_formula_payloads(self) -> None:
        client = TestClient(app)
        payload = {
            "filename": "INV_Test_Injection.csv",
            "protocol": "Modbus",
            "category": "Inverter",
            "manufacturer": "=CMD|' /C calc'!A0",
            "model": "+1+1",
            "auto_tag": False,
            "registers": [
                {
                    "reg_type": "3",
                    "address": "40001",
                    "data_type": "U16",
                    "operation": "",
                    "name": "=CMD|' /C calc'!A0",
                    "tag": "-@SUM",
                    "factor": "1.0",
                    "offset": "0.0",
                    "unit": ";injected;col",
                    "action": "4",
                },
                {
                    "reg_type": "3",
                    "address": "40002",
                    "data_type": "U16",
                    "operation": "",
                    "name": "Line1\r\nLine2",
                    "tag": "+1+1",
                    "factor": "1.0",
                    "offset": "0.0",
                    "unit": "W",
                    "action": "4",
                },
            ],
        }
        response = client.post("/api/definition/revalidate", json=payload)
        assert response.status_code == 200
        data = response.json()
        parsed_rows = list(csv.reader(io.StringIO(data["csv_content"]), delimiter=";"))

        assert len(parsed_rows) == 3
        for row in parsed_rows:
            assert len(row) == 11

        assert parsed_rows[0][2].startswith("'")
        assert parsed_rows[0][3].startswith("'")
        assert parsed_rows[1][5].startswith("'")
        assert parsed_rows[1][6].startswith("'")
        assert parsed_rows[2][6].startswith("'")
        assert "\r" not in parsed_rows[2][5] and "\n" not in parsed_rows[2][5]


# ==============================================================================
# 4. ENCODING QUIRKS (UTF-8 BOM, CP1252, NFKD FRENCH ACCENTS)
# ==============================================================================
class TestEncodingAndNormalizationQuirks:
    """Verifies resilient input decoding and strict UTF-8 no-BOM CRLF output."""

    def test_utf8_bom_input_produces_no_bom_crlf_output(self, tmp_path: Path) -> None:
        src = tmp_path / "bom_input.csv"
        content = "Address,Name,Type,Unit\n40001,Grid Voltage,U16,V\n"
        src.write_bytes(b"\xef\xbb\xbf" + content.encode("utf-8"))

        out = tmp_path / "INV_BOM_Test.csv"
        cfg = GeneratorConfig(
            input_file=str(src),
            output=str(out),
            manufacturer="BOM",
            model="Test",
            strict_validation=True,
        )
        assert run_generator(cfg) is True
        _assert_strict_utf8_no_bom_crlf(out.read_bytes())

    def test_cp1252_degree_symbol_and_french_accents_nfkd(self, tmp_path: Path) -> None:
        src = tmp_path / "cp1252_french.csv"
        raw_text = (
            "Address;Name;Type;Unit\n"
            "40001;Température Onduleur;I16;°C\n"
            "40002;Énergie Réactive Totale;U32;kVArh\n"
        )
        src.write_bytes(raw_text.encode("cp1252"))

        ext = Extractor()
        cleaned = list(ext.map_and_clean(ext.extract_from_csv(str(src))))
        assert len(cleaned) == 2

        out = tmp_path / "INV_Encoding_French.csv"
        gen = Generator()
        processed = list(gen.process_rows(cleaned))
        hdr = CSVHeaderConfig(
            manufacturer="Encoding",
            model="French",
            protocol="Modbus",
            category="Inverter",
        )
        assert gen.write_output_csv(str(out), processed, config=hdr, validation_strict=True)

        raw_out = out.read_bytes()
        _assert_strict_utf8_no_bom_crlf(raw_out)

        rows = list(csv.reader(io.StringIO(raw_out.decode("utf-8")), delimiter=";"))
        assert len(rows) == 3
        assert rows[1][6] == "temperature_onduleur"
        assert rows[2][6] == "energie_reactive_totale"
        assert "°C" in rows[1][9]

    def test_process_rows_multilingual_diacritics_nfkd_folding(self) -> None:
        """Verify French, German, and Spanish diacritics fold to ASCII base letters instead of dropping."""
        gen = Generator()
        rows = [
            {
                "Address": "40001",
                "Name": "Température Onduleur",
                "Type": "I16",
                "RegisterType": "3",
            },
            {
                "Address": "40002",
                "Name": "Énergie Réactive Totale",
                "Type": "U32",
                "RegisterType": "3",
            },
            {
                "Address": "40004",
                "Name": "Überspannung Netz",
                "Type": "U16",
                "RegisterType": "3",
            },
            {
                "Address": "40005",
                "Name": "Señal Corriente",
                "Type": "U16",
                "RegisterType": "3",
            },
        ]
        processed = list(gen.process_rows(rows))
        tags = [row["Tag"] for row in processed]
        assert tags == [
            "temperature_onduleur",
            "energie_reactive_totale",
            "uberspannung_netz",
            "senal_corriente",
        ]


# ==============================================================================
# 5. CROSS-PLATFORM PATH HANDLING & TRAVERSAL DEFENSE
# ==============================================================================
class TestCrossPlatformPathsAndTraversal:
    """Verifies forward/backslash normalization and traversal rejection."""

    def test_forward_and_backslash_paths_work_equally(self, tmp_path: Path) -> None:
        sub = tmp_path / "nested" / "dir"
        sub.mkdir(parents=True)
        src = sub / "map.csv"
        src.write_text("Address,Name,Type\n40001,Power,U16\n", encoding="utf-8")

        out_fwd = str(sub / "INV_Path_Fwd.csv").replace("\\", "/")
        assert (
            run_generator(
                GeneratorConfig(
                    input_file=str(src).replace("\\", "/"),
                    output=out_fwd,
                    manufacturer="Path",
                    model="Fwd",
                    strict_validation=True,
                )
            )
            is True
        )
        assert Path(out_fwd).is_file()

        # Windows supports both '/' and '\' as directory separators; on POSIX '\' is a literal char.
        if os.name == "nt":
            out_bck = str(sub / "INV_Path_Bck.csv").replace("/", "\\")
            assert (
                run_generator(
                    GeneratorConfig(
                        input_file=str(src).replace("/", "\\"),
                        output=out_bck,
                        manufacturer="Path",
                        model="Bck",
                        strict_validation=True,
                    )
                )
                is True
            )
            assert Path(out_bck).is_file()

    def test_api_revalidate_strips_path_traversal(self) -> None:
        client = TestClient(app)
        for malicious_name in ("../evil", "..\\..\\evil.csv", "/etc/passwd"):
            payload = {
                "filename": malicious_name,
                "protocol": "Modbus",
                "category": "Inverter",
                "manufacturer": "Sec",
                "model": "Test",
                "auto_tag": False,
                "registers": [
                    {
                        "reg_type": "3",
                        "address": "40001",
                        "data_type": "U16",
                        "operation": "",
                        "name": "Voltage",
                        "tag": "U_AC",
                        "factor": "0.1",
                        "offset": "0.0",
                        "unit": "V",
                        "action": "4",
                    }
                ],
            }
            resp = client.post("/api/definition/revalidate", json=payload)
            assert resp.status_code == 200
            returned_name = resp.json()["filename"]
            assert "/" not in returned_name
            assert "\\" not in returned_name
            assert ".." not in returned_name
            assert returned_name.endswith(".csv")


# ==============================================================================
# 6. SUNSPEC TOPOLOGIES & DISCOVERY ORCHESTRATOR URL EXTENSION HANDLING
# ==============================================================================
class TestSunSpecTopologiesAndDiscoveryURL:
    """Verifies SunSpec PICS evaluation/generation across topologies & Discovery URL extensions."""

    @pytest.mark.parametrize(
        "models,expected_topology,expected_prefix",
        [
            ({1: 65, 102: 50, 120: 26}, SunSpecTopology.SPLIT_PHASE, "INV"),
            ({1: 65, 204: 105}, SunSpecTopology.THREE_PHASE_DELTA, "MET"),
            ({1: 65, 802: 62}, SunSpecTopology.STORAGE, "BAT"),
        ],
    )
    def test_sunspec_pics_evaluation_and_generation_topologies(
        self,
        tmp_path: Path,
        models: dict[int, int],
        expected_topology: SunSpecTopology,
        expected_prefix: str,
    ) -> None:
        pics_models = {}
        addr = 40002
        for mid, length in models.items():
            pics_models[mid] = PICSModel(
                model_id=mid, address=addr, length=length, is_supported=True
            )
            addr += 2 + length

        pics_doc = PICSDocument(
            manufacturer="TopoBrand",
            model_name=f"Unit-{expected_topology.value}",
            models=pics_models,
        )
        evaluator = SunSpecRelevanceEvaluator()
        decision = evaluator.evaluate(pics_doc=pics_doc)

        assert decision.should_generate is True
        assert len(decision.targets) == 1
        target = decision.targets[0]
        assert target.topology == expected_topology
        assert target.prefix == expected_prefix

        gen = SunSpecDefinitionGenerator()
        res = gen.generate(target, output_dir=tmp_path, pics_doc=pics_doc, force_overwrite=True)
        assert res.is_valid, f"SunSpec pillar validation failed: {res.issues}"
        assert res.register_count > 0
        ok, issues = verify_file_pillars(res.output_path, strict_crlf=True)
        assert ok, f"verify_file_pillars failed: {issues}"

    def test_discovery_orchestrator_uses_url_extension_for_csv(self) -> None:
        csv_bytes = (
            b"PDU Address,Name,Type,Factor,Unit,Action\n"
            b"32064,Active Power,I32,0.001,kW,R\n"
            b"32066,Grid Voltage,U16,0.1,V,R\n"
        )
        identity = IdentityCandidate(
            manufacturer="Huawei",
            model_family="SUN2000",
            exact_model="SUN2000-100KTL-M1",
            confidence_score=0.98,
        )
        doc_cand = DocumentCandidate(
            source_url="https://vendor.example/docs/modbus_map.csv?download=1",
            title="SUN2000 Modbus Map",
            publisher="Huawei",
            relevance_rank=1,
        )
        fetch_res = FetchResult(
            outcome=FetchOutcome.SUCCESS,
            file_bytes=csv_bytes,
            sha256="a" * 64,
            content_type="text/csv; charset=utf-8",
            final_url="https://vendor.example/docs/modbus_map.csv?download=1",
        )

        orchestrator = WorkflowOrchestrator()
        with (
            patch.object(orchestrator.resolver, "resolve", return_value=[identity]),
            patch.object(
                orchestrator.discovery, "discover", new_callable=AsyncMock, return_value=[doc_cand]
            ),
            patch.object(
                orchestrator.fetcher, "fetch", new_callable=AsyncMock, return_value=fetch_res
            ),
            patch.object(
                orchestrator.extractor,
                "extract_from_bytes",
                wraps=orchestrator.extractor.extract_from_bytes,
            ) as spy_extract,
        ):
            result = asyncio.run(orchestrator.run("Huawei SUN2000-100KTL-M1"))

        assert result.success is True
        assert result.status in (
            ValidationStatus.VALIDATED_OFFLINE,
            ValidationStatus.REVIEW_REQUIRED,
        )
        assert result.csv_content is not None
        assert "Active Power" in result.csv_content
        spy_extract.assert_called_once()
        called_filename = spy_extract.call_args.kwargs.get("filename") or (
            spy_extract.call_args.args[1] if len(spy_extract.call_args.args) > 1 else ""
        )
        assert called_filename.lower().endswith(".csv"), (
            f"Expected orchestrator to derive .csv extension from final_url, got {called_filename!r}"
        )

    def test_verify_file_pillars_check_filename_toggle(self, tmp_path: Path) -> None:
        """Verify check_filename=False validates all content pillars while allowing custom names."""
        custom_csv = tmp_path / "custom_export.csv"
        valid_bytes = (
            b"Modbus;Inverter;Vendor;Model;;;;;;;\r\n"
            b"1;3;40001;U16;;Grid Voltage;U_AC_1;0.100000;0.000000;V;4\r\n"
        )
        custom_csv.write_bytes(valid_bytes)

        ok_default, issues_default = verify_file_pillars(custom_csv, strict_crlf=True)
        assert not ok_default
        assert any("does not follow readable pattern" in iss for iss in issues_default)

        ok_custom, issues_custom = verify_file_pillars(
            custom_csv, strict_crlf=True, check_filename=False
        )
        assert ok_custom, f"Unexpected content pillar errors: {issues_custom}"

        # Content pillar violations must still fail even when check_filename=False
        bad_bom_csv = tmp_path / "custom_bom.csv"
        bad_bom_csv.write_bytes(b"\xef\xbb\xbf" + valid_bytes)
        ok_bom, issues_bom = verify_file_pillars(
            bad_bom_csv, strict_crlf=True, check_filename=False
        )
        assert not ok_bom
        assert any("BOM" in iss for iss in issues_bom)
