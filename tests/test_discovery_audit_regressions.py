"""Offline regression tests for the existing discovery pipeline."""

import csv
import io
from unittest.mock import AsyncMock, patch

import pytest

from DefFileGenerator.discovery.models import ExportTarget, FetchOutcome, ValidationStatus
from DefFileGenerator.discovery.orchestrator import AutonomousPipelineResult, WorkflowOrchestrator


async def run_manual(
    data: bytes,
    filename: str = "manual.csv",
    *,
    target: ExportTarget = ExportTarget.WEBDYN_SUNPM,
) -> AutonomousPipelineResult:
    pipeline = WorkflowOrchestrator()
    discover = AsyncMock(side_effect=AssertionError("Manual input must remain offline"))
    with patch.object(pipeline.discovery, "discover", discover):
        result = await pipeline.run(
            "Huawei SUN2000-100KTL-M1",
            override_file_bytes=data,
            override_filename=filename,
            target=target,
        )
    discover.assert_not_awaited()
    return result


@pytest.mark.anyio
@pytest.mark.parametrize("bad_address", [b"unreadable", b"-11", b"1-11"])
async def test_unresolved_address_blocks_definition(bad_address: bytes) -> None:
    data = b"Address,Name,Type\n10,Power,U16\n" + bad_address + b",Temperature,U16\n"
    result = await run_manual(data)
    assert result.status == ValidationStatus.REVIEW_REQUIRED
    assert not result.success
    assert result.csv_content is None
    assert result.validation is not None
    assert result.validation.reconciliation["unresolved_rows"] == 1


@pytest.mark.anyio
@pytest.mark.parametrize("bad_type,scale", [(b"unknown", b"1"), (b"U16", b"nan")])
async def test_unresolved_type_or_scaling_blocks_definition(bad_type: bytes, scale: bytes) -> None:
    data = b"Address,Name,Type,Scale\n10,Power,U16,1\n11,Temperature," + bad_type + b"," + scale
    result = await run_manual(data)
    assert result.status == ValidationStatus.REVIEW_REQUIRED
    assert not result.success
    assert result.csv_content is None


@pytest.mark.anyio
async def test_empty_manual_input_cannot_trigger_network_fallback() -> None:
    result = await run_manual(b"")
    assert result.status == ValidationStatus.FAILED_EXTRACTION
    assert not result.success
    assert result.csv_content is None


@pytest.mark.anyio
async def test_unimplemented_classic_target_does_not_return_sunpm_csv() -> None:
    result = await run_manual(
        b"Address,Name,Type\n10,Power,U16\n",
        target=ExportTarget.WEBDYN_CLASSIC,
    )
    assert result.status == ValidationStatus.FAILED_VALIDATION
    assert not result.success
    assert result.csv_content is None


@pytest.mark.anyio
async def test_html_table_and_target_signed_word_order() -> None:
    result = await run_manual(
        b"<html><table><tr><th>Address</th><th>Name</th><th>Type</th></tr>\n"
        b"<tr><td>12</td><td>Power, phase 1</td><td>S32_W</td></tr></table></html>",
        "manual.html",
    )
    assert result.success, result.error_message
    _, row = csv.reader(io.StringIO(result.csv_content), delimiter=";")
    assert row[2:4] == ["12", "I32_W"]
    assert row[5] == "Power, phase 1"


@pytest.mark.anyio
async def test_full_register_span_must_fit_modbus_address_space() -> None:
    valid = await run_manual(b"Address,Name,Type\n65534,Power,U32\n")
    assert valid.success, valid.error_message
    invalid = await run_manual(b"Address,Name,Type\n65535,Power,U32\n")
    assert invalid.status == ValidationStatus.FAILED_VALIDATION
    assert invalid.csv_content is None


@pytest.mark.anyio
async def test_fetcher_uses_the_validated_address_and_original_tls_name(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from unittest.mock import MagicMock

    from DefFileGenerator.discovery import document_fetcher

    client = AsyncMock()
    session = AsyncMock()
    session.__aenter__.return_value = client
    client_factory = MagicMock(return_value=session)
    response = MagicMock(is_redirect=False, status_code=200, headers={"content-length": "5000"})
    stream = AsyncMock()
    stream.__aenter__.return_value = response
    client.stream = MagicMock(return_value=stream)
    monkeypatch.setattr(
        "DefFileGenerator.discovery.document_fetcher.httpx.AsyncClient", client_factory
    )
    monkeypatch.setattr(
        document_fetcher, "validate_target_url", lambda url: (True, "", ["93.184.216.34"])
    )

    result = await document_fetcher.DocumentFetcher(max_bytes=1000).fetch(
        "https://documents.example.org/guide.pdf"
    )

    assert result.outcome == FetchOutcome.OVERSPEC_BYTES
    request_args, request_kwargs = client.stream.call_args
    assert str(request_args[1]) == "https://93.184.216.34/guide.pdf"
    assert request_kwargs["headers"]["Host"] == "documents.example.org"
    assert request_kwargs["extensions"]["sni_hostname"] == "documents.example.org"
    assert client_factory.call_args.kwargs["trust_env"] is False


@pytest.mark.anyio
async def test_discovery_does_not_invent_manufacturer_domains() -> None:
    from DefFileGenerator.discovery.models import IdentityCandidate
    from DefFileGenerator.discovery.source_discovery import SourceDiscovery

    identity = IdentityCandidate(
        manufacturer="Example Manufacturer", model_family="X", exact_model="X100"
    )
    assert await SourceDiscovery().discover(identity) == []


@pytest.mark.anyio
async def test_profile_types_and_explicit_function_code_are_preserved() -> None:
    result = await run_manual(
        b"PDU Address,Name,Type,Function Code,Multiplier\n"
        b"40001,Temperature,I32_W,4,100\n"
        b"40003,Frequency,F32_W,4,1\n"
        b"40005,Total,I64,4,1\n"
    )
    assert result.success, result.error_message
    _, *rows = csv.reader(io.StringIO(result.csv_content), delimiter=";")
    assert [row[1:4] for row in rows] == [
        ["4", "40001", "I32_W"],
        ["4", "40003", "F32_W"],
        ["4", "40005", "I64"],
    ]
    assert rows[0][7] == "100.000000"


@pytest.mark.anyio
@pytest.mark.parametrize(
    "header, row",
    [
        (b"Address,Name,Type,Scale\n", b"11,Temperature,U16,100\n"),
        (b"Address,Name,Type,Scale\n", b"40001,Temperature,U16,1\n"),
    ],
)
async def test_ambiguous_source_semantics_block_export(header: bytes, row: bytes) -> None:
    result = await run_manual(header + b"10,Power,U16,1\n" + row)
    assert result.status == ValidationStatus.REVIEW_REQUIRED
    assert result.csv_content is None


@pytest.mark.anyio
async def test_definition_does_not_round_nonzero_coefficient_to_zero() -> None:
    result = await run_manual(b"Address,Name,Type,Factor\n10,Power,U16,1e-8\n")
    assert result.status == ValidationStatus.FAILED_VALIDATION
    assert result.csv_content is None
    assert result.error_message is not None
    assert "precision" in result.error_message.lower()


@pytest.mark.anyio
async def test_csv_name_containing_html_word_remains_csv() -> None:
    result = await run_manual(b"Address,Name,Type\n10,Display <table> text,U16\n")
    assert result.success, result.error_message


def test_unencodable_dns_label_gets_a_structured_rejection(monkeypatch: pytest.MonkeyPatch) -> None:
    from DefFileGenerator.discovery import document_fetcher

    def reject_encoding(*args: object, **kwargs: object) -> None:
        raise UnicodeEncodeError("ascii", "x", 0, 1, "invalid DNS label")

    monkeypatch.setattr(
        "DefFileGenerator.discovery.document_fetcher.socket.getaddrinfo", reject_encoding
    )
    allowed, reason, addresses = document_fetcher.validate_target_url(
        "https://documents.example.org/guide.pdf"
    )
    assert not allowed
    assert reason
    assert addresses == []


@pytest.mark.anyio
async def test_registers_in_different_function_spaces_do_not_overlap() -> None:
    result = await run_manual(
        b"Address,Name,Type,Function Code\n10,Control,U32,3\n10,Measurement,U32,4\n"
    )
    assert result.success, result.error_message
    assert result.model is not None
    assert len(result.model.registers) == 2


@pytest.mark.anyio
async def test_duplicate_names_remain_unique_after_suffix_collision() -> None:
    result = await run_manual(b"Address,Name,Type\n10,Output,U16\n11,Output,U16\n12,Output_2,U16\n")
    assert result.success, result.error_message
    _, *rows = csv.reader(io.StringIO(result.csv_content), delimiter=";")
    assert [row[5] for row in rows] == ["Output", "Output_3", "Output_2"]
