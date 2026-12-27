"""Comprehensive Phase B tests for Autonomous Discovery (revisions, ledger, 3-tier cache, offline guard, canonical extractors)."""

from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import os
import threading
import time
import zipfile
from collections.abc import Callable
from pathlib import Path
from unittest.mock import AsyncMock, MagicMock, patch

import pytest

from DefFileGenerator.cli.commands_catalog import discover_command
from DefFileGenerator.discovery.cache import DiscoveryCache, validate_sha256_key
from DefFileGenerator.discovery.document_extractor import DocumentExtractor, ExtractedTable
from DefFileGenerator.discovery.document_fetcher import DocumentFetcher
from DefFileGenerator.discovery.evidence_reporter import EvidenceReporter
from DefFileGenerator.discovery.identity_resolver import IdentityResolver
from DefFileGenerator.discovery.metadata_detector import (
    detect_source_metadata,
    extract_revision_tokens,
)
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    CanonicalRegisterRecord,
    DispositionLedger,
    DocumentCandidate,
    FetchOutcome,
    FetchResult,
    IdentityCandidate,
    ValidationOutcome,
    ValidationStatus,
)
from DefFileGenerator.discovery.orchestrator import WorkflowOrchestrator
from DefFileGenerator.discovery.source_discovery import SourceDiscovery
from DefFileGenerator.extractor import SUPPORTED_EXTRACT_EXTENSIONS


@pytest.fixture
def anyio_backend() -> str:
    return "asyncio"


def _build_minimal_docx(rows: list[list[str]]) -> bytes:
    """Builds a minimal valid OOXML .docx archive containing one w:tbl."""
    tr_xml = []
    for row in rows:
        cells = "".join(f"<w:tc><w:p><w:r><w:t>{cell}</w:t></w:r></w:p></w:tc>" for cell in row)
        tr_xml.append(f"<w:tr>{cells}</w:tr>")
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body><w:tbl>{''.join(tr_xml)}</w:tbl></w:body>"
        "</w:document>"
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("word/document.xml", doc_xml)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# 1. Hardware / Firmware Revision Matching & AMBIGUOUS_MODEL Disambiguation
# ---------------------------------------------------------------------------


class TestRevisionMatchingAndDisambiguation:
    def test_extract_revision_tokens_matrix(self) -> None:
        assert extract_revision_tokens("Dyness DH200Y V1.18") == (None, "V1.18")
        assert extract_revision_tokens("Huawei SUN2000 HW Rev B FW R023") == ("B", "R023")
        assert extract_revision_tokens("GoodWe MT Hardware Rev. 2.1 Version V2.2") == (
            "2.1",
            "V2.2",
        )
        assert extract_revision_tokens("Acme X100 HW V1.2") == ("V1.2", None)
        assert extract_revision_tokens("Grid Voltage 230V 50Hz") == (None, None)

        meta = detect_source_metadata(
            filename="Acme_X100_V2.2.pdf",
            text_sample="Acme X100 Inverter\nHW Rev B\nFW R023\n",
        )
        assert meta.hardware_revision == "B"
        assert meta.firmware_version == "R023"

    def test_identity_resolver_ambiguous_variants_and_explicit_selection(
        self, tmp_path: Path
    ) -> None:
        catalog_file = tmp_path / "CATALOG.json"
        catalog_file.write_text(
            json.dumps(
                {
                    "items": [
                        {
                            "manufacturer": "SofarSolar",
                            "model": "60KTL",
                            "prefix": "INV",
                            "hardware_revision": "Rev A",
                            "firmware_version": "V1.18",
                        },
                        {
                            "manufacturer": "SofarSolar",
                            "model": "60KTL-G2",
                            "prefix": "INV",
                            "hardware_revision": "Rev B",
                            "firmware_version": "V2.2",
                        },
                        {
                            "manufacturer": "Dyness",
                            "model": "DH200Y",
                            "prefix": "BAT",
                            "hardware_revision": "Rev A",
                            "firmware_version": "V1.18",
                        },
                        {
                            "manufacturer": "Dyness",
                            "model": "DH200Y",
                            "prefix": "BAT",
                            "hardware_revision": "Rev B",
                            "firmware_version": "V2.2",
                        },
                    ]
                }
            ),
            encoding="utf-8",
        )

        resolver = IdentityResolver(catalog_path=catalog_file)

        # Ambiguous variant query
        ambiguous = resolver.resolve("Sofar Solar 60KTL")
        assert len(ambiguous) == 2
        assert all(c.is_ambiguous for c in ambiguous)
        assert {c.exact_model for c in ambiguous} == {"60KTL", "60KTL-G2"}
        assert any("60KTL-G2" in f for f in ambiguous[0].distinguishing_factors)
        assert any("FW V2.2" in f for f in ambiguous[0].distinguishing_factors)

        # Explicit variant selection resolves ambiguity
        resolved_var = resolver.resolve("Sofar Solar 60KTL", selected_variant="60KTL-G2")
        assert len(resolved_var) == 1
        assert resolved_var[0].is_ambiguous is False
        assert resolved_var[0].exact_model == "60KTL-G2"
        assert resolved_var[0].hardware_revision == "Rev B"
        assert resolved_var[0].firmware_version == "V2.2"

        # Ambiguous revision on identical model name
        ambig_rev = resolver.resolve("Dyness DH200Y")
        assert len(ambig_rev) == 2
        assert all(c.is_ambiguous for c in ambig_rev)

        # Inline firmware token resolves ambiguity
        resolved_fw = resolver.resolve("Dyness DH200Y V2.2")
        assert len(resolved_fw) == 1
        assert resolved_fw[0].is_ambiguous is False
        assert resolved_fw[0].firmware_version == "V2.2"
        assert resolved_fw[0].category == "Battery"

        # Explicit hardware revision token ("HW Rev B") resolves ambiguity
        resolved_hw = resolver.resolve("Dyness DH200Y", hardware_revision="HW Rev B")
        assert len(resolved_hw) == 1
        assert resolved_hw[0].is_ambiguous is False
        assert resolved_hw[0].hardware_revision == "Rev B"

    @pytest.mark.anyio
    async def test_orchestrator_ambiguous_model_and_disambiguation_flow(
        self, tmp_path: Path
    ) -> None:
        catalog_file = tmp_path / "CATALOG.json"
        catalog_file.write_text(
            json.dumps(
                {
                    "items": [
                        {
                            "manufacturer": "SofarSolar",
                            "model": "60KTL",
                            "prefix": "INV",
                            "firmware_version": "V1.18",
                        },
                        {
                            "manufacturer": "SofarSolar",
                            "model": "60KTL-G2",
                            "prefix": "INV",
                            "firmware_version": "V2.2",
                        },
                    ]
                }
            ),
            encoding="utf-8",
        )
        orchestrator = WorkflowOrchestrator(resolver=IdentityResolver(catalog_path=catalog_file))
        csv_bytes = b"Address,Name,Type,Unit\n10,Active Power,U16,W\n"

        ambig_res = await orchestrator.run(
            "Sofar Solar 60KTL",
            override_file_bytes=csv_bytes,
            override_filename="sofar.csv",
        )
        assert not ambig_res.success
        assert ambig_res.status == ValidationStatus.AMBIGUOUS_MODEL
        assert len(ambig_res.identity_candidates) == 2
        assert ambig_res.identity is not None
        assert len(ambig_res.identity.distinguishing_factors) == 2

        resolved_res = await orchestrator.run(
            "Sofar Solar 60KTL",
            override_file_bytes=csv_bytes,
            override_filename="sofar.csv",
            selected_variant="60KTL-G2",
        )
        assert resolved_res.success, resolved_res.error_message
        assert resolved_res.status == ValidationStatus.VALIDATED_OFFLINE
        assert resolved_res.identity is not None
        assert resolved_res.identity.exact_model == "60KTL-G2"


# ---------------------------------------------------------------------------
# 2. Disposition Reconciliation Ledger, OCR Review Gate, Cancellation
# ---------------------------------------------------------------------------


class TestDispositionReconciliationAndCancellation:
    @pytest.mark.anyio
    async def test_reconciliation_ledger_tracks_converted_skipped_review_and_failed(
        self,
    ) -> None:
        orchestrator = WorkflowOrchestrator()
        mixed_csv = (
            b"Address,Name,Type,Unit\n"
            b"10,Active Power,U16,W\n"
            b"11,Reserved,U16,\n"
            b"12,Spare,U16,\n"
            b"bad_addr,Grid Voltage,U16,V\n"
            b",Missing Address,U16,V\n"
        )
        res = await orchestrator.run(
            "Huawei SUN2000-100KTL-M1",
            override_file_bytes=mixed_csv,
            override_filename="mixed.csv",
        )
        assert not res.success
        assert res.status == ValidationStatus.REVIEW_REQUIRED
        assert res.reconciliation_ledger is not None
        ledger = res.reconciliation_ledger
        assert ledger.total_extracted == 5
        assert ledger.converted == 1
        assert ledger.skipped_reserved == 2
        assert ledger.review_required == 1
        assert ledger.failed_extraction == 1
        assert ledger.cancelled == 0
        assert ledger.verify_invariant() is True
        assert res.evidence_report is not None
        assert "Disposition Reconciliation Ledger" in res.evidence_report
        assert "`SKIPPED_RESERVED` | `2`" in res.evidence_report

    @pytest.mark.anyio
    async def test_reserved_rows_skipped_cleanly_from_validated_csv(self) -> None:
        orchestrator = WorkflowOrchestrator()
        csv_bytes = (
            b"Address,Name,Type,Unit\n"
            b"10,Active Power,U16,W\n"
            b"11,Reserved,U16,\n"
            b"12,Grid Frequency,U16,Hz\n"
        )
        res = await orchestrator.run(
            "Huawei SUN2000-100KTL-M1",
            override_file_bytes=csv_bytes,
            override_filename="clean.csv",
        )
        assert res.success, res.error_message
        assert res.csv_content is not None
        assert "Reserved" not in res.csv_content
        assert res.reconciliation_ledger is not None
        assert res.reconciliation_ledger.total_extracted == 3
        assert res.reconciliation_ledger.converted == 2
        assert res.reconciliation_ledger.skipped_reserved == 1
        assert res.reconciliation_ledger.verify_invariant() is True

    @pytest.mark.anyio
    async def test_ocr_rows_routed_to_review_required_disposition(self) -> None:
        orchestrator = WorkflowOrchestrator()
        ocr_tables = [
            ExtractedTable(
                source_format="ocr",
                page_number=1,
                table_index=1,
                headers=["Address", "Name", "Type", "Unit"],
                rows=[["10", "Voltage", "U16", "V"], ["11", "Current", "U16", "A"]],
                is_ocr=True,
                confidence=0.72,
            )
        ]
        with patch.object(orchestrator.extractor, "extract_from_bytes", return_value=ocr_tables):
            res = await orchestrator.run(
                "Huawei SUN2000-100KTL-M1",
                override_file_bytes=b"%PDF-1.4 scanned",
                override_filename="scan.pdf",
                enable_ocr=True,
            )
        assert not res.success
        assert res.status == ValidationStatus.REVIEW_REQUIRED
        assert res.csv_content is None
        assert res.reconciliation_ledger is not None
        assert res.reconciliation_ledger.total_extracted == 2
        assert res.reconciliation_ledger.converted == 0
        assert res.reconciliation_ledger.review_required == 2
        assert res.reconciliation_ledger.verify_invariant() is True
        assert res.validation is not None
        assert res.validation.reconciliation["REVIEW_REQUIRED"] == 2

    @pytest.mark.anyio
    async def test_cancellation_returns_cancelled_status_and_ledger(self) -> None:
        orchestrator = WorkflowOrchestrator()
        cancel_ev = threading.Event()
        cancel_ev.set()
        res = await orchestrator.run(
            "Huawei SUN2000-100KTL-M1",
            override_file_bytes=b"Address,Name,Type\n10,Power,U16\n",
            override_filename="test.csv",
            cancel_event=cancel_ev,
        )
        assert not res.success
        assert res.status == ValidationStatus.CANCELLED
        assert res.csv_content is None
        assert res.reconciliation_ledger is not None
        assert res.reconciliation_ledger.verify_invariant() is True

        # Mid-pipeline cancellation after extraction
        calls = 0

        def _cancel_after_extract() -> bool:
            nonlocal calls
            calls += 1
            return calls >= 4

        res_mid = await orchestrator.run(
            "Huawei SUN2000-100KTL-M1",
            override_file_bytes=b"Address,Name,Type\n10,Power,U16\n11,Voltage,U16\n",
            override_filename="test.csv",
            cancel_check=_cancel_after_extract,
        )
        assert not res_mid.success
        assert res_mid.status == ValidationStatus.CANCELLED
        assert res_mid.reconciliation_ledger is not None
        assert res_mid.reconciliation_ledger.total_extracted == 2
        assert res_mid.reconciliation_ledger.cancelled == 2
        assert res_mid.reconciliation_ledger.verify_invariant() is True

    def test_evidence_reporter_json_and_markdown_ledger(self) -> None:
        model = CanonicalEquipmentModel(
            manufacturer="Huawei",
            model="SUN2000",
            registers=[
                CanonicalRegisterRecord(
                    id="r1", name="Power", address=10, factor=1.0, unit="W", action_code=4
                )
            ],
        )
        doc = DocumentCandidate(source_url="local://manual.csv", title="Manual", publisher="User")
        fetch = FetchResult(
            outcome=FetchOutcome.SUCCESS,
            file_bytes=b"abc",
            sha256="a" * 64,
            content_type="text/csv",
            final_url="local://manual.csv",
        )
        ledger = DispositionLedger(total_extracted=2, converted=1, skipped_reserved=1)
        val = ValidationOutcome(
            status=ValidationStatus.VALIDATED_OFFLINE,
            pillar_statuses={"naming": True},
            disposition_ledger=ledger,
        )
        reporter = EvidenceReporter()
        json_ledger = reporter.generate_json_ledger(model, doc, fetch, val)
        assert json_ledger["reconciliation"]["total_extracted"] == 2
        assert json_ledger["reconciliation"]["invariant_valid"] is True
        assert json_ledger["reconciliation"]["dispositions"]["SKIPPED_RESERVED"] == 1


# ---------------------------------------------------------------------------
# 3. 3-Tier SHA-256 Content-Addressed Cache
# ---------------------------------------------------------------------------


class TestDiscoveryThreeTierCache:
    def test_cache_key_validation_and_integrity_guards(self, tmp_path: Path) -> None:
        cache = DiscoveryCache(tmp_path / "cache")
        with pytest.raises(ValueError, match="Invalid SHA-256"):
            validate_sha256_key("../escape")
        with pytest.raises(ValueError, match="Invalid SHA-256"):
            validate_sha256_key("abc123")

        payload = b"Address,Name,Type\n10,Power,U16\n"
        sha = hashlib.sha256(payload).hexdigest()
        with pytest.raises(ValueError, match="SHA-256 mismatch"):
            cache.put_downloaded("b" * 64, payload, {})

        entry_dir = cache.put_downloaded(sha, payload, {"source": "test"})
        assert entry_dir == (tmp_path / "cache" / "downloaded" / sha).resolve()
        got = cache.get_downloaded(sha)
        assert got is not None
        assert got[0] == payload

        # Corrupt payload on disk must be rejected & evicted
        (entry_dir / "payload.bin").write_bytes(b"corrupted")
        assert cache.get_downloaded(sha) is None
        assert not cache.has_downloaded(sha)

    def test_cache_bounded_lru_eviction(self, tmp_path: Path) -> None:
        cache = DiscoveryCache(
            tmp_path / "cache", max_entries_per_tier=2, max_total_bytes=1024 * 1024
        )
        shas = []
        for idx in range(3):
            data = f"payload-{idx}".encode()
            sha = hashlib.sha256(data).hexdigest()
            shas.append(sha)
            entry = cache.put_downloaded(sha, data, {"idx": idx})
            assert entry is not None
            # Ensure strictly increasing mtimes across fast writes
            ts = time.time() + idx * 10
            os.utime(entry, (ts, ts))

        assert not cache.has_downloaded(shas[0])
        assert cache.has_downloaded(shas[1])
        assert cache.has_downloaded(shas[2])

    @pytest.mark.anyio
    async def test_orchestrator_uses_3_tier_cache_across_runs(self, tmp_path: Path) -> None:
        cache = DiscoveryCache(tmp_path / "cache")
        orchestrator = WorkflowOrchestrator(cache=cache)
        csv_bytes = b"Address,Name,Type,Unit\n10,Active Power,U16,W\n11,Voltage,U16,V\n"
        sha = hashlib.sha256(csv_bytes).hexdigest()

        res1 = await orchestrator.run(
            "Huawei SUN2000-100KTL-M1",
            override_file_bytes=csv_bytes,
            override_filename="manual.csv",
        )
        assert res1.success, res1.error_message
        assert res1.cache_hit_tier is None
        assert (tmp_path / "cache" / "downloaded" / sha / "payload.bin").is_file()
        assert (tmp_path / "cache" / "extracted" / sha / "extracted.json").is_file()
        assert (tmp_path / "cache" / "approved" / sha / "definition.csv").is_file()
        assert (tmp_path / "cache" / "approved" / sha / "scorecard.json").is_file()
        assert (tmp_path / "cache" / "approved" / sha / "evidence_ledger.json").is_file()

        # Second run must hit Tier 3 ("approved") without calling extractor again
        with patch.object(
            orchestrator.extractor,
            "extract_from_bytes",
            side_effect=AssertionError("Tier 3 cache should bypass extraction"),
        ):
            res2 = await orchestrator.run(
                "Huawei SUN2000-100KTL-M1",
                override_file_bytes=csv_bytes,
                override_filename="manual.csv",
            )
        assert res2.success
        assert res2.cache_hit_tier == "approved"
        assert res2.csv_content == res1.csv_content


# ---------------------------------------------------------------------------
# 4. Offline-By-Default Network Guard (--allow-online)
# ---------------------------------------------------------------------------


class TestOfflineByDefaultGuard:
    @pytest.mark.anyio
    async def test_source_discovery_offline_by_default(self) -> None:
        identity = IdentityCandidate(
            manufacturer="Huawei", model_family="SUN2000", exact_model="SUN2000-100KTL-M1"
        )
        assert await SourceDiscovery().discover(identity) == []
        online_cands = await SourceDiscovery(allow_online=True).discover(identity)
        assert len(online_cands) >= 1

    @pytest.mark.anyio
    async def test_document_fetcher_offline_by_default(self) -> None:
        fetcher = DocumentFetcher()
        res = await fetcher.fetch("https://example.com/manual.pdf")
        assert res.outcome == FetchOutcome.ACCESS_RESTRICTED
        assert "disabled" in (res.error_message or "").lower()

        with patch("httpx.AsyncClient") as mock_client:
            res_explicit = await fetcher.fetch("https://example.com/manual.pdf", allow_online=False)
            assert res_explicit.outcome == FetchOutcome.ACCESS_RESTRICTED
            mock_client.assert_not_called()

        # Online mode still enforces SSRF & HTTPS downgrade guards
        online_fetcher = DocumentFetcher(allow_online=True)
        ssrf_res = await online_fetcher.fetch("http://127.0.0.1:8000/secret.pdf")
        assert ssrf_res.outcome == FetchOutcome.BLOCKED_SSRF

        downgrade_resp = MagicMock(
            is_redirect=True, headers={"location": "http://example.com/downgrade.pdf"}
        )
        mock_client_inst = MagicMock()
        mock_client_inst.__aenter__ = AsyncMock(return_value=mock_client_inst)
        mock_client_inst.__aexit__ = AsyncMock(return_value=None)
        stream_ctx = MagicMock()
        stream_ctx.__aenter__ = AsyncMock(return_value=downgrade_resp)
        stream_ctx.__aexit__ = AsyncMock(return_value=None)
        mock_client_inst.stream.return_value = stream_ctx

        with (
            patch(
                "DefFileGenerator.discovery.document_fetcher.validate_target_url",
                return_value=(True, "", ["93.184.216.34"]),
            ),
            patch("httpx.AsyncClient", return_value=mock_client_inst),
        ):
            down_res = await online_fetcher.fetch("https://example.com/manual.pdf")
        assert down_res.outcome == FetchOutcome.BLOCKED_SSRF

    @pytest.mark.anyio
    async def test_orchestrator_blocks_online_lookup_by_default(self) -> None:
        orchestrator = WorkflowOrchestrator()
        res = await orchestrator.run("Huawei SUN2000-100KTL-M1")
        assert not res.success
        assert res.status == ValidationStatus.BLOCKED_ACCESS
        assert "disabled by default" in (res.error_message or "").lower()

    def test_cli_discover_command_passes_allow_online_flag(self, tmp_path: Path) -> None:
        args_offline = argparse.Namespace(
            query="Huawei SUN2000-100KTL-M1",
            target="webdyn_sunpm",
            document=None,
            output=str(tmp_path / "out.csv"),
            report=None,
            force=True,
            ocr=True,
            sunspec="off",
            sunspec_base=None,
            sunspec_ports=None,
            allow_online=False,
        )
        with pytest.raises(SystemExit) as exc:
            discover_command(args_offline)
        assert exc.value.code == 1

        args_online = argparse.Namespace(**{**vars(args_offline), "allow_online": True})
        with patch(
            "DefFileGenerator.discovery.orchestrator.WorkflowOrchestrator.run",
            new_callable=AsyncMock,
        ) as mock_run:
            mock_run.return_value = MagicMock(
                success=True,
                status=ValidationStatus.VALIDATED_OFFLINE,
                identity=IdentityCandidate(
                    manufacturer="Huawei", model_family="SUN2000", exact_model="SUN2000"
                ),
                model=CanonicalEquipmentModel(
                    manufacturer="Huawei", model="SUN2000", category="Inverter"
                ),
                csv_content="Modbus;Inverter;Huawei;SUN2000;;;;;;;\r\n1;3;10;U16;;P;;1.000000;0.000000;W;4\r\n",
                evidence_report=None,
            )
            discover_command(args_online)
        assert (tmp_path / "out.csv").is_file()


# ---------------------------------------------------------------------------
# 5. Canonical Extractor Wiring Across Formats
# ---------------------------------------------------------------------------


class TestCanonicalExtractorWiring:
    def test_derive_extract_filename_covers_all_supported_extensions(self) -> None:
        for ext in sorted(SUPPORTED_EXTRACT_EXTENSIONS):
            derived = WorkflowOrchestrator._derive_extract_filename(
                f"https://example.com/docs/manual{ext}", "", ""
            )
            assert derived == f"manual{ext}"

        assert (
            WorkflowOrchestrator._derive_extract_filename("", "", "text/markdown") == "document.md"
        )
        assert (
            WorkflowOrchestrator._derive_extract_filename("", "", "application/yaml")
            == "document.yaml"
        )
        assert (
            WorkflowOrchestrator._derive_extract_filename(
                "",
                "",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
            == "document.docx"
        )

    @pytest.mark.anyio
    @pytest.mark.parametrize(
        ("filename", "payload_factory"),
        [
            (
                "huawei_map.md",
                lambda: (
                    b"# Huawei SUN2000 Holding Registers\n\n"
                    b"| PDU Address | Name | Type | Factor | Unit |\n"
                    b"| --- | --- | --- | --- | --- |\n"
                    b"| 32064 | Active Power | I32 | 0.001 | kW |\n"
                ),
            ),
            (
                "huawei_map.yaml",
                lambda: (
                    b"holding_registers:\n"
                    b"  - address: 100\n"
                    b"    name: Active Power\n"
                    b"    type: I32\n"
                    b"    factor: 0.001\n"
                    b"    unit: kW\n"
                ),
            ),
            (
                "huawei_map.docx",
                lambda: _build_minimal_docx(
                    [
                        ["PDU Address", "Name", "Type", "Factor", "Unit"],
                        ["32064", "Active Power", "I32", "0.001", "kW"],
                    ]
                ),
            ),
            (
                "model_103.json",
                lambda: json.dumps(
                    {
                        "id": 103,
                        "base_address": 40070,
                        "group": {
                            "name": "inverter",
                            "points": [
                                {
                                    "name": "Mn",
                                    "label": "Manufacturer",
                                    "type": "string",
                                    "size": 16,
                                },
                                {
                                    "name": "W",
                                    "label": "AC Power",
                                    "type": "int16",
                                    "units": "W",
                                    "sf": -1,
                                },
                            ],
                        },
                    }
                ).encode("utf-8"),
            ),
        ],
    )
    async def test_orchestrator_end_to_end_canonical_formats(
        self, filename: str, payload_factory: Callable[[], bytes]
    ) -> None:
        orchestrator = WorkflowOrchestrator()
        payload = payload_factory()
        res = await orchestrator.run(
            "Huawei SUN2000-100KTL-M1",
            override_file_bytes=payload,
            override_filename=filename,
        )
        assert res.success, f"{filename} failed: {res.error_message}"
        assert res.csv_content is not None
        rows = list(csv.reader(io.StringIO(res.csv_content), delimiter=";"))
        assert len(rows) >= 2
        if filename == "model_103.json":
            by_name = {r[5]: r for r in rows[1:]}
            assert by_name["Manufacturer"][3] == "STRING"
            assert by_name["AC Power"][7] == "0.100000"

    def test_document_extractor_handles_all_formats_directly(self) -> None:
        extractor = DocumentExtractor()
        md_tables = extractor.extract_from_bytes(
            b"| Address | Name | Type |\n| --- | --- | --- |\n| 10 | Power | U16 |\n",
            filename="regs.md",
        )
        assert len(md_tables) == 1
        assert md_tables[0].source_format == "md"
