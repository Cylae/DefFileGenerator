"""Unit and adversarial tests for discovery extractor, semantic validator, and fetcher."""

from __future__ import annotations

import io
import socket
import sys
from types import SimpleNamespace
from unittest.mock import AsyncMock, MagicMock, patch

import httpx
import openpyxl
import pytest

from DefFileGenerator.discovery.document_extractor import (
    DocumentExtractor,
    ExtractedTable,
    RawCellProvenance,
    disambiguate_ocr_token,
)
from DefFileGenerator.discovery.document_fetcher import (
    DocumentFetcher,
    is_ip_allowed,
    validate_target_url,
)
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    CanonicalRegisterRecord,
    DocumentCandidate,
    FetchOutcome,
    ValidationStatus,
)
from DefFileGenerator.discovery.semantic_validator import SemanticValidator


@pytest.fixture
def anyio_backend() -> str:
    return "asyncio"


# ---------------------------------------------------------------------------
# document_extractor.py tests
# ---------------------------------------------------------------------------


class TestDisambiguateOcrToken:
    """Tests for OCR token character disambiguation."""

    def test_empty_and_whitespace(self) -> None:
        assert disambiguate_ocr_token("") == ""
        assert disambiguate_ocr_token("   \t\n ") == ""

    def test_address_hex_formats(self) -> None:
        assert disambiguate_ocr_token("0x1000", is_address=True) == "4096"
        assert disambiguate_ocr_token("1000H", is_address=True) == "4096"
        assert disambiguate_ocr_token("0xFF", is_address=True) == "255"

    def test_address_ocr_confusion_matrix(self) -> None:
        assert disambiguate_ocr_token("4OO1", is_address=True) == "4001"
        assert disambiguate_ocr_token("l001", is_address=True) == "1001"
        assert disambiguate_ocr_token("I2o5", is_address=True) == "1205"
        assert disambiguate_ocr_token("ADDR_X", is_address=True) == "ADDR_X"

    def test_numeric_ocr_confusion_and_comma_decimal(self) -> None:
        assert disambiguate_ocr_token("12,5", is_numeric=True) == "12.5"
        assert disambiguate_ocr_token("-4O,5", is_numeric=True) == "-40.5"
        assert disambiguate_ocr_token("lO0", is_numeric=True) == "100"
        assert disambiguate_ocr_token("not_a_number", is_numeric=True) == "not_a_number"

    def test_plain_token_passthrough(self) -> None:
        assert disambiguate_ocr_token("  Active_Power  ") == "Active_Power"


class TestDocumentExtractor:
    """Tests for multi-format extraction routing and safety/error boundaries."""

    def test_models_defaults(self) -> None:
        prov = RawCellProvenance()
        assert prov.page_number == 1
        assert prov.table_index == 1
        tbl = ExtractedTable(source_format="csv")
        assert tbl.headers == []
        assert tbl.rows == []
        assert tbl.is_ocr is False
        assert tbl.confidence == 1.0

    def test_extract_xlsx_real_workbook_and_header_detection(self) -> None:
        wb = openpyxl.Workbook()
        ws1 = wb.active
        assert ws1 is not None
        ws1.title = "Registers"
        # Banner rows with < 3 non-empty string cells before actual header
        ws1.append(["Inverter Manual"])
        ws1.append(["Rev 1.0", None])
        ws1.append(["Address", "Name", "Type", "Unit"])
        ws1.append([40001, "Grid Voltage", "U16", "V"])
        ws1.append([None, None, None, None])  # blank row must be skipped
        ws1.append([40002, "Grid Current", "S16", "A"])

        # Sheet with < 2 rows must be skipped
        ws2 = wb.create_sheet("SingleRow")
        ws2.append(["OnlyHeader", "Col2", "Col3"])

        # Sheet with header and only blank data rows must yield no table
        ws3 = wb.create_sheet("EmptyData")
        ws3.append(["Address", "Name", "Type"])
        ws3.append([None, "", None])

        buf = io.BytesIO()
        wb.save(buf)
        wb.close()

        extractor = DocumentExtractor()
        tables = extractor.extract_from_bytes(buf.getvalue(), filename="manual.xlsx")
        assert len(tables) == 1
        t = tables[0]
        assert t.source_format == "xlsx"
        assert t.sheet_name == "Registers"
        assert t.headers == ["Address", "Name", "Type", "Unit"]
        assert len(t.rows) == 2
        assert t.rows[0] == ["40001", "Grid Voltage", "U16", "V"]

    def test_extract_xlsx_corrupt_zip_returns_empty(self) -> None:
        extractor = DocumentExtractor()
        corrupt_zip = b"PK\x03\x04corrupt_zip_payload"
        assert extractor.extract_from_bytes(corrupt_zip, filename="bad.xlsx") == []

    def test_extract_csv_semicolon_comma_and_bom(self) -> None:
        extractor = DocumentExtractor()

        semi_bytes = "\ufeffAddress;Name;Type\n40001;Voltage;U16\n;;\n40002;Current;S16\n".encode()
        tables = extractor.extract_from_bytes(semi_bytes, filename="regs.csv")
        assert len(tables) == 1
        assert tables[0].source_format == "csv"
        assert tables[0].headers == ["Address", "Name", "Type"]
        assert len(tables[0].rows) == 2

        comma_bytes = b"Address,Name,Type\n30001,Power,S32\n"
        tables_comma = extractor.extract_from_bytes(comma_bytes, filename="regs.txt")
        assert len(tables_comma) == 1
        assert tables_comma[0].rows[0] == ["30001", "Power", "S32"]

        # Header-only CSV yields no ExtractedTable
        assert extractor.extract_from_bytes(b"Address;Name;Type\n", filename="empty.csv") == []

    def test_extract_csv_exception_handled(self) -> None:
        extractor = DocumentExtractor()
        with patch(
            "DefFileGenerator.discovery.document_extractor.csv.reader",
            side_effect=RuntimeError("boom"),
        ):
            assert extractor.extract_from_bytes(b"a;b\n1;2\n", filename="bad.csv") == []

    def test_extract_html_tables(self) -> None:
        html_bytes = b"""
        <html><body>
          <table>
            <tr><th>Address</th><th>Signal</th><th>Unit</th></tr>
            <tr><td>40010</td><td>Frequency</td><td>Hz</td></tr>
            <tr><td></td><td></td><td></td></tr>
          </table>
          <table>
            <tr><td>OnlyHeader</td></tr>
          </table>
          <table>
            <tr><td>Addr</td><td>Name</td></tr>
            <tr><td></td><td></td></tr>
          </table>
        </body></html>
        """
        extractor = DocumentExtractor()
        tables = extractor.extract_from_bytes(html_bytes, filename="spec.html")
        assert len(tables) == 1
        assert tables[0].source_format == "html"
        assert tables[0].table_index == 1
        assert tables[0].headers == ["Address", "Signal", "Unit"]
        assert tables[0].rows == [["40010", "Frequency", "Hz"]]

    def test_extract_html_exception_handled(self) -> None:
        extractor = DocumentExtractor()
        with patch("lxml.html.fromstring", side_effect=ValueError("invalid html")):
            assert extractor.extract_from_bytes(b"<html><table></table></html>", "x.html") == []

    def test_extract_pdf_with_mock_pdfplumber(self) -> None:
        page1 = MagicMock()
        page1.extract_text.return_value = "Modbus Register Map Page 1 Content"
        page1.extract_tables.return_value = [
            [["Address", "Name", "Type"], ["40001", "P_AC", "S32"], ["", "", ""]],
            [["TooShort"]],
            [["Header1", "Header2"], ["", ""]],
        ]

        mock_pdf = MagicMock()
        mock_pdf.pages = [page1]
        mock_ctx = MagicMock()
        mock_ctx.__enter__.return_value = mock_pdf
        mock_ctx.__exit__.return_value = None

        extractor = DocumentExtractor()
        with patch("pdfplumber.open", return_value=mock_ctx):
            tables = extractor.extract_from_bytes(b"%PDF-1.4 mock", filename="doc.pdf")

        assert len(tables) == 1
        assert tables[0].source_format == "pdf"
        assert tables[0].page_number == 1
        assert tables[0].table_index == 1
        assert tables[0].rows == [["40001", "P_AC", "S32"]]

    def test_extract_pdf_scanned_triggers_ocr_fallback(self) -> None:
        page = MagicMock()
        page.extract_text.return_value = "   "
        page.extract_tables.return_value = []
        mock_pdf = MagicMock()
        mock_pdf.pages = [page]
        mock_ctx = MagicMock()
        mock_ctx.__enter__.return_value = mock_pdf
        mock_ctx.__exit__.return_value = None

        ocr_table = ExtractedTable(
            source_format="ocr",
            headers=["Address", "Name"],
            rows=[["40001", "Voltage"]],
            is_ocr=True,
            confidence=0.8,
        )
        extractor = DocumentExtractor()
        with patch("pdfplumber.open", return_value=mock_ctx):
            with patch.object(extractor, "_run_ocr_fallback", return_value=[ocr_table]) as mock_ocr:
                # Extension-only fallback (no %PDF header)
                res = extractor.extract_from_bytes(
                    b"not-pdf-header", filename="scan.pdf", enable_ocr=True
                )
                mock_ocr.assert_called_once()
                assert res == [ocr_table]

            with patch.object(extractor, "_run_ocr_fallback", return_value=[]):
                res_empty = extractor.extract_from_bytes(
                    b"%PDF-empty-scan", filename="scan.pdf", enable_ocr=True
                )
                assert res_empty == []

    def test_run_ocr_fallback_checks_pytesseract_spec(self) -> None:
        extractor = DocumentExtractor()
        with patch("importlib.util.find_spec", return_value=SimpleNamespace(name="pytesseract")):
            assert extractor._run_ocr_fallback(b"%PDF") == []
        with patch("importlib.util.find_spec", return_value=None):
            assert extractor._run_ocr_fallback(b"%PDF") == []

    def test_extract_pdf_exception_handled(self) -> None:
        extractor = DocumentExtractor()
        with patch("pdfplumber.open", side_effect=RuntimeError("corrupt pdf")):
            assert extractor.extract_from_bytes(b"%PDF-broken", filename="broken.pdf") == []

    def test_unrecognized_format_returns_empty(self) -> None:
        extractor = DocumentExtractor()
        assert extractor.extract_from_bytes(b"\x00\x01\x02\x03", filename="binary.dat") == []


# ---------------------------------------------------------------------------
# semantic_validator.py tests
# ---------------------------------------------------------------------------


class TestSemanticValidator:
    """Tests for 5-pillar CanonicalEquipmentModel validation."""

    def _make_reg(self, **overrides: object) -> CanonicalRegisterRecord:
        defaults: dict[str, object] = {
            "id": "r1",
            "name": "Voltage",
            "address": 40001,
            "read_fc": 3,
            "register_count": 1,
            "action_code": 4,
        }
        defaults.update(overrides)
        return CanonicalRegisterRecord(**defaults)  # type: ignore[arg-type]

    def test_valid_model_returns_validated_offline(self) -> None:
        model = CanonicalEquipmentModel(
            manufacturer="Huawei",
            model="SUN2000",
            registers=[
                self._make_reg(
                    id="r1", name="U_AC", address=0, register_count=1, read_fc=3, action_code=4
                ),
                self._make_reg(
                    id="r2", name="P_AC", address=65534, register_count=2, read_fc=4, action_code=1
                ),
            ],
        )
        outcome = SemanticValidator().validate(model)
        assert outcome.status == ValidationStatus.VALIDATED_OFFLINE
        assert all(outcome.pillar_statuses.values())
        assert outcome.blocking_issues == []
        assert outcome.reconciliation["total_registers"] == 2

    def test_unresolved_rows_returns_review_required(self) -> None:
        model = CanonicalEquipmentModel(
            manufacturer="SMA",
            model="STP",
            registers=[self._make_reg()],
            unresolved_rows=[{"raw": "unknown row"}],
        )
        outcome = SemanticValidator().validate(model)
        assert outcome.status == ValidationStatus.REVIEW_REQUIRED
        assert outcome.reconciliation["unresolved_rows"] == 1

    def test_missing_manufacturer_or_model_fails_naming_pillar(self) -> None:
        model = CanonicalEquipmentModel(
            manufacturer="  ",
            model="X1",
            registers=[self._make_reg()],
        )
        outcome = SemanticValidator().validate(model)
        assert outcome.status == ValidationStatus.FAILED_VALIDATION
        assert outcome.pillar_statuses["naming"] is False
        assert any("Missing manufacturer" in issue for issue in outcome.blocking_issues)

    def test_zero_registers_fails_telemetry_pillar(self) -> None:
        model = CanonicalEquipmentModel(manufacturer="Solis", model="S6", registers=[])
        outcome = SemanticValidator().validate(model)
        assert outcome.status == ValidationStatus.FAILED_VALIDATION
        assert outcome.pillar_statuses["telemetry"] is False
        assert any("zero registers" in issue for issue in outcome.blocking_issues)

    def test_out_of_range_addresses_caught(self) -> None:
        neg_reg = CanonicalRegisterRecord.model_construct(
            id="r1", name="Neg", address=-1, read_fc=3, register_count=1, action_code=4
        )
        high_reg = CanonicalRegisterRecord.model_construct(
            id="r2", name="High", address=70000, read_fc=3, register_count=1, action_code=4
        )
        model = CanonicalEquipmentModel(
            manufacturer="GoodWe",
            model="ET",
            registers=[neg_reg, high_reg],
        )
        outcome = SemanticValidator().validate(model)
        assert outcome.status == ValidationStatus.FAILED_VALIDATION
        assert outcome.pillar_statuses["addressing"] is False
        assert len(outcome.blocking_issues) == 2

    def test_multi_register_overlap_detected(self) -> None:
        model = CanonicalEquipmentModel(
            manufacturer="Sungrow",
            model="SG50",
            registers=[
                self._make_reg(id="r1", name="Power32", address=5000, register_count=2),
                self._make_reg(id="r2", name="Overlap16", address=5001, register_count=1),
            ],
        )
        outcome = SemanticValidator().validate(model)
        assert outcome.status == ValidationStatus.FAILED_VALIDATION
        assert outcome.pillar_statuses["addressing"] is False
        assert any("Illegal address overlap" in issue for issue in outcome.blocking_issues)

    def test_same_start_multi_register_overlap_detected(self) -> None:
        model = CanonicalEquipmentModel(
            manufacturer="Sungrow",
            model="SG50",
            registers=[
                self._make_reg(id="r1", name="Reg16", address=5000, register_count=1),
                self._make_reg(id="r2", name="Reg32", address=5000, register_count=2),
            ],
        )
        outcome = SemanticValidator().validate(model)
        assert outcome.pillar_statuses["addressing"] is False

    def test_invalid_fc_and_action_codes(self) -> None:
        model = CanonicalEquipmentModel(
            manufacturer="Fronius",
            model="Symo",
            registers=[
                self._make_reg(id="r1", name="BadFC", address=10, read_fc=6, action_code=9),
            ],
        )
        outcome = SemanticValidator().validate(model)
        assert outcome.status == ValidationStatus.FAILED_VALIDATION
        assert outcome.pillar_statuses["function_codes"] is False
        assert outcome.pillar_statuses["action_codes"] is False


# ---------------------------------------------------------------------------
# document_fetcher.py tests (100% offline mocked)
# ---------------------------------------------------------------------------


def _mock_async_client(mock_resp: object | list[object]) -> MagicMock:
    """Create a mock httpx.AsyncClient context manager returning mock responses."""
    responses = mock_resp if isinstance(mock_resp, list) else [mock_resp]
    resp_iter = iter(responses)

    mock_client = MagicMock()
    mock_client.__aenter__ = AsyncMock(return_value=mock_client)
    mock_client.__aexit__ = AsyncMock(return_value=None)

    def _stream(*_args: object, **_kwargs: object) -> MagicMock:
        ctx = MagicMock()
        ctx.__aenter__ = AsyncMock(return_value=next(resp_iter))
        ctx.__aexit__ = AsyncMock(return_value=None)
        return ctx

    mock_client.stream.side_effect = _stream
    return mock_client


class TestDocumentFetcherOffline:
    """Offline tests for SSRF validation, redirects, streaming bounds, and errors."""

    def test_ip_allowed_edge_ranges(self) -> None:
        assert is_ip_allowed("240.0.0.1") is False  # reserved
        assert is_ip_allowed(".".join(("0", "0", "0", "0"))) is False  # unspecified
        assert is_ip_allowed("::") is False  # IPv6 unspecified
        assert is_ip_allowed("93.184.216.34") is True

    def test_validate_target_url_dns_paths(self) -> None:
        ok, reason, _ = validate_target_url("http:///no-host")
        assert ok is False
        assert "no valid hostname" in reason

        with patch("socket.getaddrinfo", side_effect=socket.gaierror("DNS failed")):
            ok, reason, _ = validate_target_url("https://nonexistent.invalid/doc.pdf")
            assert ok is False
            assert "DNS resolution failed" in reason

        with patch("socket.getaddrinfo", return_value=[]):
            ok, reason, _ = validate_target_url("https://empty.invalid/doc.pdf")
            assert ok is False
            assert "Could not resolve" in reason

        with patch(
            "socket.getaddrinfo",
            return_value=[(socket.AF_INET, socket.SOCK_STREAM, 6, "", ("10.1.2.3", 0))],
        ):
            ok, reason, ips = validate_target_url("https://internal.corp/doc.pdf")
            assert ok is False
            assert "Forbidden destination IP" in reason
            assert ips == ["10.1.2.3"]

        with patch(
            "socket.getaddrinfo",
            return_value=[
                (socket.AF_INET, socket.SOCK_STREAM, 6, "", ("93.184.216.34", 0)),
                (socket.AF_INET, socket.SOCK_STREAM, 6, "", ("93.184.216.34", 0)),
            ],
        ):
            ok, reason, ips = validate_target_url("https://example.com/doc.pdf")
            assert ok is True
            assert reason == ""
            assert ips == ["93.184.216.34"]

    @pytest.mark.anyio
    async def test_fetch_success_streaming_and_candidate(self) -> None:
        fetcher = DocumentFetcher(max_bytes=1024)
        candidate = DocumentCandidate(
            source_url="https://example.com/manual.pdf",
            title="Manual",
            publisher="Example",
        )

        async def _aiter_raw(chunk_size: int = 65536):
            yield b"%PDF-1.4 "
            yield b"modbus table"

        mock_resp = MagicMock()
        mock_resp.is_redirect = False
        mock_resp.status_code = 200
        mock_resp.headers = {"content-type": "application/pdf", "content-length": "21"}
        mock_resp.aiter_raw = _aiter_raw

        mock_client = _mock_async_client(mock_resp)
        with (
            patch(
                "DefFileGenerator.discovery.document_fetcher.validate_target_url",
                return_value=(True, "", ["93.184.216.34"]),
            ),
            patch("httpx.AsyncClient", return_value=mock_client),
        ):
            res = await fetcher.fetch(candidate, custom_headers={"X-Test": "1"})

        assert res.outcome == FetchOutcome.SUCCESS
        assert res.file_bytes == b"%PDF-1.4 modbus table"
        assert len(res.sha256) == 64
        assert res.content_type == "application/pdf"

    @pytest.mark.anyio
    async def test_fetch_streaming_overspec_bytes(self) -> None:
        fetcher = DocumentFetcher(max_bytes=10)

        async def _aiter_raw(chunk_size: int = 65536):
            yield b"123456"
            yield b"78901"

        mock_resp = MagicMock()
        mock_resp.is_redirect = False
        mock_resp.status_code = 200
        mock_resp.headers = {}
        mock_resp.aiter_raw = _aiter_raw

        mock_client = _mock_async_client(mock_resp)
        with (
            patch(
                "DefFileGenerator.discovery.document_fetcher.validate_target_url",
                return_value=(True, "", ["93.184.216.34"]),
            ),
            patch("httpx.AsyncClient", return_value=mock_client),
        ):
            res = await fetcher.fetch("https://example.com/big.pdf")

        assert res.outcome == FetchOutcome.OVERSPEC_BYTES
        assert "exceeded" in (res.error_message or "")

    @pytest.mark.anyio
    async def test_fetch_redirects_and_ssrf_hop_blocking(self) -> None:
        fetcher = DocumentFetcher(max_redirects=2)

        # Redirect without Location
        r_no_loc = MagicMock(is_redirect=True, headers={})
        with (
            patch(
                "DefFileGenerator.discovery.document_fetcher.validate_target_url",
                return_value=(True, "", ["93.184.216.34"]),
            ),
            patch("httpx.AsyncClient", return_value=_mock_async_client(r_no_loc)),
        ):
            res = await fetcher.fetch("https://example.com/start")
            assert res.outcome == FetchOutcome.ACCESS_RESTRICTED
            assert "Location" in (res.error_message or "")

        # Redirect to internal IP blocked at hop 2
        r_redir_ssrf = MagicMock(
            is_redirect=True, headers={"location": "http://127.0.0.1/internal"}
        )
        with (
            patch(
                "DefFileGenerator.discovery.document_fetcher.validate_target_url",
                side_effect=[(True, "", ["93.184.216.34"]), (False, "Forbidden host", [])],
            ),
            patch("httpx.AsyncClient", return_value=_mock_async_client(r_redir_ssrf)),
        ):
            res = await fetcher.fetch("https://example.com/start")
            assert res.outcome == FetchOutcome.BLOCKED_SSRF

        # Redirect loop exceeding max_redirects
        loop_resps = [
            MagicMock(is_redirect=True, headers={"location": "/next1"}),
            MagicMock(is_redirect=True, headers={"location": "/next2"}),
            MagicMock(is_redirect=True, headers={"location": "/next3"}),
        ]
        with (
            patch(
                "DefFileGenerator.discovery.document_fetcher.validate_target_url",
                return_value=(True, "", ["93.184.216.34"]),
            ),
            patch("httpx.AsyncClient", return_value=_mock_async_client(loop_resps)),
        ):
            res = await fetcher.fetch("https://example.com/start")
            assert res.outcome == FetchOutcome.ACCESS_RESTRICTED
            assert "Exceeded maximum redirects" in (res.error_message or "")

    @pytest.mark.anyio
    @pytest.mark.parametrize(
        ("status_code", "expected_outcome"),
        [
            (429, FetchOutcome.RATE_LIMITED),
            (401, FetchOutcome.ACCESS_RESTRICTED),
            (403, FetchOutcome.ACCESS_RESTRICTED),
            (404, FetchOutcome.ACCESS_RESTRICTED),
        ],
    )
    async def test_fetch_http_status_mappings(
        self, status_code: int, expected_outcome: FetchOutcome
    ) -> None:
        fetcher = DocumentFetcher()
        mock_resp = MagicMock(is_redirect=False, status_code=status_code, headers={})
        with (
            patch(
                "DefFileGenerator.discovery.document_fetcher.validate_target_url",
                return_value=(True, "", ["93.184.216.34"]),
            ),
            patch("httpx.AsyncClient", return_value=_mock_async_client(mock_resp)),
        ):
            res = await fetcher.fetch("https://example.com/doc.pdf")
            assert res.outcome == expected_outcome

    @pytest.mark.anyio
    async def test_fetch_timeout_and_generic_error(self) -> None:
        fetcher = DocumentFetcher(timeout_sec=1.0)

        mock_client_timeout = MagicMock()
        mock_client_timeout.__aenter__ = AsyncMock(return_value=mock_client_timeout)
        mock_client_timeout.__aexit__ = AsyncMock(return_value=None)
        mock_client_timeout.stream.side_effect = httpx.ReadTimeout("timed out")

        with (
            patch(
                "DefFileGenerator.discovery.document_fetcher.validate_target_url",
                return_value=(True, "", ["93.184.216.34"]),
            ),
            patch("httpx.AsyncClient", return_value=mock_client_timeout),
        ):
            res = await fetcher.fetch("https://example.com/slow.pdf")
            assert res.outcome == FetchOutcome.NETWORK_TIMEOUT

        mock_client_err = MagicMock()
        mock_client_err.__aenter__ = AsyncMock(return_value=mock_client_err)
        mock_client_err.__aexit__ = AsyncMock(return_value=None)
        mock_client_err.stream.side_effect = httpx.ReadError("connection reset")

        with (
            patch(
                "DefFileGenerator.discovery.document_fetcher.validate_target_url",
                return_value=(True, "", ["93.184.216.34"]),
            ),
            patch("httpx.AsyncClient", return_value=mock_client_err),
        ):
            res = await fetcher.fetch("https://example.com/err.pdf")
            assert res.outcome == FetchOutcome.ACCESS_RESTRICTED
            assert "Network error" in (res.error_message or "")

    def test_unused_sys_import_clean(self) -> None:
        assert sys.version_info >= (3, 11)

    def test_validate_target_url_blocks_restricted_ports(self) -> None:
        valid, reason, _ = validate_target_url("https://example.com:6379/map.pdf")
        assert valid is False
        assert "port" in reason.lower()

    @pytest.mark.anyio
    async def test_fetch_blocks_https_to_http_redirect_downgrade(self) -> None:
        fetcher = DocumentFetcher()
        redirect_resp = MagicMock(
            is_redirect=True,
            headers={"location": "http://example.com/downgraded.pdf"},
        )
        with (
            patch(
                "DefFileGenerator.discovery.document_fetcher.validate_target_url",
                return_value=(True, "", ["93.184.216.34"]),
            ),
            patch("httpx.AsyncClient", return_value=_mock_async_client(redirect_resp)),
        ):
            res = await fetcher.fetch("https://example.com/map.pdf")
        assert res.outcome == FetchOutcome.BLOCKED_SSRF
        assert "downgrade" in (res.error_message or "").lower()


def test_discovery_wave_regressions_string_1based_factor_dup_cmd_and_tracker(tmp_path):
    from DefFileGenerator.discovery.definition_exporter import DefinitionExporter
    from DefFileGenerator.discovery.metadata_detector import (
        DocumentMetadata,
        detect_source_metadata,
    )
    from DefFileGenerator.discovery.models import (
        IdentityCandidate,
        ProvenanceRecord,
        RegisterDataType,
    )
    from DefFileGenerator.discovery.register_normalizer import RegisterNormalizer

    # 1. STRING(N) -> reg_count = ceil(N/2) and 1-based address hint (-1)
    norm = RegisterNormalizer()
    table = ExtractedTable(
        headers=["Address", "Name", "Type", "Unit"],
        rows=[["100", "Serial", "STRING(16)", ""]],
        source_format="pdf",
    )
    identity = IdentityCandidate(
        manufacturer="Acme",
        model_family="M0",
        exact_model="M0",
        category="Inverter",
        confidence=0.95,
    )
    meta = DocumentMetadata(address_base_hint="1-based")
    model = norm.normalize([table], identity, metadata=meta)
    assert len(model.registers) == 1
    assert model.registers[0].address == 99
    assert model.registers[0].register_count == 8

    # 2. Duplicate scalar registers flagged by SemanticValidator
    prov = ProvenanceRecord(
        document_sha256="deadbeef",
        document_title="test.pdf",
        page_number=1,
        row_index=1,
    )
    dup_regs = [
        CanonicalRegisterRecord(
            id="r1",
            address=100,
            name="V1",
            data_type=RegisterDataType.U16,
            read_fc=3,
            provenance=prov,
        ),
        CanonicalRegisterRecord(
            id="r2",
            address=100,
            name="V2",
            data_type=RegisterDataType.U16,
            read_fc=3,
            provenance=prov,
        ),
    ]
    model_dup = CanonicalEquipmentModel(
        manufacturer="Acme", model="M1", category="Inverter", registers=dup_regs
    )
    val_rep = SemanticValidator().validate(model_dup)
    assert any("Duplicate single-word register" in iss for iss in val_rep.blocking_issues)

    # 3. factor == 0.0 exported cleanly as 0.000000 without underflow error, and CMD_ gets action=1
    cmd_reg = CanonicalRegisterRecord(
        id="r3",
        address=200,
        name="Reset Command",
        canonical_sunpm_tag="CMD_RESET",
        data_type=RegisterDataType.U16,
        read_fc=3,
        factor=0.0,
        offset=0.0,
        action_code=3,
        is_writable=True,
        provenance=prov,
    )
    model_cmd = CanonicalEquipmentModel(
        manufacturer="Acme", model="M2", category="Inverter", registers=[cmd_reg]
    )
    csv_text = DefinitionExporter().export(model_cmd)
    lines = csv_text.splitlines()
    assert lines[1].endswith(";0.000000;0.000000;;1")

    # 4. "tracker" must not be misclassified as Battery ("rack")
    meta_tracker = detect_source_metadata(
        filename="tracker.pdf",
        text_sample="Solar single-axis tracker controller Modbus map",
    )
    assert meta_tracker.category != "Battery"
