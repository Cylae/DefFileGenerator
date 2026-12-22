"""
Unit and integration tests for automatic source document metadata detection,
multi-format table recovery, expanded register normalization, and end-to-end
auto-discovery generation.
"""

from __future__ import annotations

import csv
import io
import json
from unittest.mock import MagicMock, patch

import pytest
from fastapi.testclient import TestClient

from DefFileGenerator.discovery.document_extractor import (
    DocumentExtractor,
    _extract_tables_from_plain_text,
)
from DefFileGenerator.discovery.metadata_detector import detect_source_metadata
from DefFileGenerator.discovery.models import (
    Endianness,
    ExportTarget,
    IdentityCandidate,
    ProtocolTransport,
    RegisterDataType,
    ValidationStatus,
)
from DefFileGenerator.discovery.orchestrator import WorkflowOrchestrator
from DefFileGenerator.discovery.register_normalizer import RegisterNormalizer
from web.app import app


class TestSourceMetadataDetection:
    def test_detects_meter_metadata_from_text_and_filename(self) -> None:
        meta = detect_source_metadata(
            filename="CHINT_DTSU666_Modbus_V1.02.pdf",
            text_sample=(
                "CHINT DTSU666 Three Phase Smart Energy Meter\n"
                "Protocol Version: V1.02.00\n"
                "RS485 Baudrate: 9600 bps, Slave ID: 1\n"
                "Addressing: 0-based protocol address\n"
                "Word order: CDAB (little-endian)\n"
            ),
            register_names=["Total Active Energy", "Grid Frequency", "Phase A Voltage"],
        )
        assert meta.manufacturer == "CHINT"
        assert meta.model == "DTSU666"
        assert meta.category == "Meter"
        assert meta.firmware_version == "V1.02.00"
        assert meta.baudrate == 9600
        assert meta.slave_id == 1
        assert meta.address_base_hint == "0-based"
        assert meta.default_endianness == Endianness.LITTLE_ENDIAN

    def test_detects_battery_and_sensor_and_sunspec_transport(self) -> None:
        bat = detect_source_metadata(
            filename="dyness_bess_protocol.xlsx",
            text_sample="Dyness BESS BMS State of Charge Cell Voltage Pack Voltage",
        )
        assert bat.manufacturer == "Dyness"
        assert bat.category == "Battery"

        sen = detect_source_metadata(
            filename="KippZonen_SMP10_Modbus.pdf",
            text_sample="Kipp & Zonen SMP10 Pyranometer Irradiance Modbus RTU",
        )
        assert sen.manufacturer == "KippZonen"
        assert sen.model == "SMP10"
        assert sen.category == "Sensor"

        sunspec = detect_source_metadata(
            filename="fronius_sunspec.pdf",
            text_sample="Fronius Inverter SunSpec Modbus TCP Port 502 Base Address 40000",
        )
        assert sunspec.manufacturer == "Fronius"
        assert sunspec.transport == ProtocolTransport.SUNSPEC_TCP
        assert sunspec.sunspec_base_address == 40000

    def test_conflicting_endianness_and_oversized_text_bounds(self) -> None:
        huge_text = ("A" * 50_000) + " Huawei SUN2000-100KTL-M1 "
        meta_bounded = detect_source_metadata(text_sample=huge_text)
        assert meta_bounded.manufacturer is None

        ambiguous = detect_source_metadata(
            text_sample="Supports both ABCD big-endian and CDAB little-endian byte order."
        )
        assert ambiguous.default_endianness is None


class TestMultiFormatDocumentExtraction:
    def test_csv_and_tsv_with_preamble_banner_skips_metadata_rows(self) -> None:
        tsv_bytes = (
            b"FoxESS P3-H3-Pro Modbus Protocol V1.05\n"
            b"Generated 2026-07-01\n"
            b"Address\tSignal Name\tData Type\tMultiplier\tUnit\tAccess\n"
            b"0x1000\tGrid Active Power\tS32\t1\tkw\tR\n"
        )
        extractor = DocumentExtractor()
        doc = extractor.extract_document_from_bytes(tsv_bytes, filename="FoxESS_P3_H3_Pro.tsv")
        assert len(doc.tables) == 1
        assert doc.tables[0].headers[0] == "Address"
        assert doc.tables[0].rows[0][1] == "Grid Active Power"
        assert doc.metadata.manufacturer == "FoxESS"
        assert doc.metadata.category == "Inverter"

    def test_xml_and_json_extraction(self) -> None:
        xml_bytes = (
            b"<modbus><point address='100' name='DC Voltage' type='uint16_t' unit='V' /></modbus>"
        )
        json_bytes = json.dumps(
            {
                "registers": [
                    {
                        "address": "0x0100",
                        "name": "Ambient Temp",
                        "type": "int16_t",
                        "multiplier": "0.1",
                        "unit": "℃",
                    }
                ]
            }
        ).encode("utf-8")

        extractor = DocumentExtractor()
        xml_tables = extractor.extract_from_bytes(xml_bytes, filename="map.xml")
        json_tables = extractor.extract_from_bytes(json_bytes, filename="map.json")
        assert len(xml_tables) == 1
        assert xml_tables[0].source_format == "xml"
        assert xml_tables[0].rows[0][1] == "DC Voltage"
        assert len(json_tables) == 1
        assert json_tables[0].source_format == "json"
        assert json_tables[0].rows[0][1] == "Ambient Temp"

    def test_plain_text_pdf_table_recovery_and_pdf_fallback(self) -> None:
        page_text = (
            "CHINT DTSU666 Energy Meter Protocol\n"
            "0x2000   Phase A Voltage      U16    0.1    V    R\n"
            "0x2002   Total Active Power   S32    0.1    kW   R\n"
        )
        tables = _extract_tables_from_plain_text(page_text, page_idx=1)
        assert len(tables) == 1
        assert len(tables[0].rows) == 2
        assert tables[0].rows[0][0] == "0x2000"

        mock_page = MagicMock()
        mock_page.extract_text.return_value = page_text
        mock_page.extract_tables.return_value = []
        mock_pdf = MagicMock()
        mock_pdf.pages = [mock_page]
        mock_pdf.__enter__.return_value = mock_pdf
        mock_pdf.__exit__.return_value = None

        with patch("pdfplumber.open", return_value=mock_pdf):
            doc = DocumentExtractor().extract_document_from_bytes(
                b"%PDF-1.4\nfake", filename="CHINT_DTSU666.pdf"
            )
        assert len(doc.tables) == 1
        assert doc.metadata.manufacturer == "CHINT"
        assert doc.metadata.category == "Meter"


class TestNormalizerAndAutoPipeline:
    def test_normalizer_expanded_types_area_fc_and_header_boundaries(self) -> None:
        extractor = DocumentExtractor()
        csv_bytes = (
            b"Region,Address,Register Name,Data Format,Register Type,Unit,Length\n"
            b"EU,10,Firmware Serial,STRING(16),Holding Register, ,4\n"
            b"EU,20,Active Power,fp32,Input Register,kw,\n"
            b"EU,30,Relay Status,bool,Coil,,\n"
        )
        doc = extractor.extract_document_from_bytes(csv_bytes, filename="meter_map.csv")
        meta = detect_source_metadata(
            filename="CHINT_DTSU666_meter.csv",
            text_sample="Word order: CDAB little-endian",
        )

        model = RegisterNormalizer().normalize(
            tables=doc.tables,
            identity=IdentityCandidate(
                manufacturer="CHINT",
                model_family="DTSU666",
                exact_model="DTSU666",
            ),
            metadata=meta,
        )
        assert model.category == "Meter"
        assert len(model.registers) == 3
        by_name = {r.name: r for r in model.registers}
        r_str = by_name["Firmware Serial"]
        r_fp = by_name["Active Power"]
        r_coil = by_name["Relay Status"]
        assert r_str.address == 10
        assert r_str.read_fc == 3
        assert r_str.data_type == RegisterDataType.STRING
        assert r_str.register_count == 4
        assert r_fp.address == 20
        assert r_fp.read_fc == 4
        assert r_fp.data_type == RegisterDataType.FLOAT32
        assert r_fp.endianness == Endianness.LITTLE_ENDIAN
        assert r_fp.unit == "kW"
        assert r_coil.address == 30
        assert r_coil.read_fc == 1
        assert r_coil.data_type == RegisterDataType.BITFIELD16

    @pytest.mark.anyio
    async def test_orchestrator_auto_detects_identity_from_document(self) -> None:
        csv_doc = (
            b"CHINT DTSU666 Smart Energy Meter Modbus Map\n"
            b"Address;Signal Name;Data Type;Multiplier;Unit;Access\n"
            b"0x2000;Voltage Phase A;uint16_t;0.1;V;R\n"
            b"0x2002;Total Active Power;int32_t;0.1;kw;R\n"
        )
        orchestrator = WorkflowOrchestrator()
        result = await orchestrator.run(
            query="auto",
            target=ExportTarget.WEBDYN_SUNPM,
            override_file_bytes=csv_doc,
            override_filename="CHINT_DTSU666.csv",
        )
        assert result.success, result.error_message
        assert result.status == ValidationStatus.VALIDATED_OFFLINE
        assert result.identity is not None
        assert result.identity.manufacturer == "CHINT"
        assert result.identity.exact_model == "DTSU666"
        assert result.model is not None
        assert result.model.category == "Meter"
        header = next(csv.reader(io.StringIO(result.csv_content), delimiter=";"))
        assert header[:4] == ["Modbus", "Meter", "CHINT", "DTSU666"]

    def test_web_upload_auto_detects_when_query_empty(self) -> None:
        json_doc = json.dumps(
            {
                "registers": [
                    {
                        "address": "10",
                        "name": "Irradiance",
                        "type": "uint16_t",
                        "multiplier": "1",
                        "unit": "W/m2",
                    }
                ]
            }
        ).encode("utf-8")
        with TestClient(app) as client:
            resp = client.post(
                "/api/discovery/upload",
                data={"query": "", "target_format": "webdyn_sunpm"},
                files={"file": ("KippZonen_SMP10_Pyranometer.json", json_doc, "application/json")},
            )
        assert resp.status_code == 200
        payload = resp.json()
        assert payload["success"] is True, payload.get("error_message")
        assert payload["manufacturer"] == "KippZonen"
        assert payload["model"] == "SMP10"
        assert payload["register_count"] == 1
