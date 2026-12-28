"""Permanent adversarial & regression test suite for Wave 1-2 hardening fixes."""

from __future__ import annotations

import asyncio
import csv
import io
import json
import zipfile
from pathlib import Path
from typing import Any
from unittest.mock import MagicMock

import pytest
from fastapi.testclient import TestClient

import DefFileGenerator
import web.app as web_app
from DefFileGenerator.cli.parser import _run_cli
from DefFileGenerator.core.types_and_addresses import is_canonical_type
from DefFileGenerator.core.validator import validate_csv_detailed
from DefFileGenerator.def_gen import Generator
from DefFileGenerator.discovery.document_extractor import DocumentExtractor
from DefFileGenerator.discovery.document_fetcher import is_ip_allowed
from DefFileGenerator.discovery.models import (
    DocumentCandidate,
    FetchOutcome,
    FetchResult,
    IdentityCandidate,
    ValidationStatus,
)
from DefFileGenerator.discovery.orchestrator import WorkflowOrchestrator
from DefFileGenerator.extractors.security import (
    ExtractionError,
    _BoundedZipStream,
    _check_excel_archive,
)
from DefFileGenerator.range_consolidator import _occupied_bitmasks
from DefFileGenerator.semantics.tags import is_canonical_sunpm_tag, normalize_tag_to_sunpm
from DefFileGenerator.sunspec.constants import SunSpecProfileGeneration, SunSpecTopology
from DefFileGenerator.sunspec.evaluator import (
    SunSpecGenerationTarget,
    SunSpecRelevanceEvaluator,
)
from DefFileGenerator.sunspec.generator import TYPE_MAPPING, SunSpecDefinitionGenerator
from DefFileGenerator.sunspec.pics_parser import PICSDocument, PICSModel
from DefFileGenerator.vendors.goodwe import write_goodwe_csv
from DefFileGenerator.virtual_lab.modbus_sim import _word_count_for_type
from web.services import library_cache


def test_core_address_types_and_tags_contracts() -> None:
    """Verify ASCII-only decimal guards, bare-hex contract, STRING_* types, and SunPM tags."""
    assert not Generator.validate_address("\u00b2", "U16")
    assert Generator.normalize_address_val("\u00b2") == "\u00b2"
    assert Generator.normalize_address_val("012") == "18"

    for dtype in ("STRING_W", "STRING_B", "STRING_WB"):
        assert is_canonical_type(dtype)

    assert not is_canonical_sunpm_tag("U_AC_L1")
    assert normalize_tag_to_sunpm("U_AC_L1") == "U_AC_1"


def test_package_lazy_getattr_resolution() -> None:
    """Verify DefFileGenerator.__getattr__ resolves heavy exports lazily and rejects unknowns."""
    for name in (
        "BatchModbusParser",
        "ExcelModbusExtractor",
        "PDFModbusParser",
        "analyze_definition_file",
        "DynessDefinitionGenerator",
    ):
        assert getattr(DefFileGenerator, name) is not None

    with pytest.raises(AttributeError):
        _ = DefFileGenerator.__getattr__("DefinitelyNonExistentExport123")


def test_validator_enforces_max_document_input_bytes(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify non-strict CSV encoding detection enforces MAX_DOCUMENT_INPUT_BYTES."""
    import DefFileGenerator.core.validator as val_mod

    csv_path = tmp_path / "oversized.csv"
    csv_path.write_text(
        "Modbus;Inverter;Vendor;Model;;;;;;;\r\n1;3;100;U16;;Power;P_AC;1.000000;0.000000;W;4\r\n",
        encoding="utf-8",
    )
    monkeypatch.setattr(val_mod, "MAX_DOCUMENT_INPUT_BYTES", 64)
    report = validate_csv_detailed(str(csv_path), strict=False)
    assert not report.is_valid
    assert any("exceeds maximum size" in iss.message for iss in report.issues)


def test_bounded_zip_stream_and_backslash_worksheet_guard() -> None:
    """Verify _BoundedZipStream reports archive_limit and checks backslash worksheet paths."""
    stream = _BoundedZipStream(
        io.BytesIO(b"A" * 200), member_limit=500, total_remaining=20, archive_limit=999
    )
    with pytest.raises(ExtractionError, match="999 bytes"):
        stream.read(100)

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr(
            "xl\\worksheets\\sheet1.xml",
            '<worksheet><mergeCells><mergeCell ref="A1:Z100000"/></mergeCells></worksheet>',
        )
    with pytest.raises(ExtractionError, match="merged regions exceed"):
        _check_excel_archive(buf.getvalue(), max_sheet_cells=100)


def test_cli_diagnostics_preserves_system_exit_zero(tmp_path: Path) -> None:
    """Verify _run_cli records success=True when a handler exits with SystemExit(0)."""
    src = tmp_path / "input.csv"
    src.write_text("Address;Name;Type\n100;Power;U16\n", encoding="utf-8")
    diag = tmp_path / "diag.json"

    def _exit_zero(_args: Any) -> None:
        raise SystemExit(0)

    with pytest.raises(SystemExit) as exc_info:
        _run_cli(
            ["extract", str(src), "--diagnostics", str(diag)],
            handlers={"extract_command": _exit_zero},
        )
    assert exc_info.value.code == 0
    payload = json.loads(diag.read_text(encoding="utf-8"))
    assert payload == {"success": True, "events": []}


def test_virtual_lab_bits_and_range_consolidator_str_bitmasks() -> None:
    """Verify 32-bit BITS word count and STR<N> consecutive register bitmasks."""
    assert _word_count_for_type("BITS", 24) == 2
    assert _word_count_for_type("BITS", 8) == 1

    masks = _occupied_bitmasks("3", "100_16", "STR16")
    assert set(masks.keys()) == {("3", addr) for addr in range(100, 108)}


@pytest.mark.parametrize(
    ("ip_str", "expected"),
    [
        ("fec0::1", False),
        ("::ffff:127.0.0.1", False),
        ("::ffff:169.254.169.254", False),
        ("100.64.0.1", False),
        ("fe80::1%eth0", False),
        ("0.0.0.0", False),
        ("127.0.0.1", False),
        ("169.254.169.254", False),
        ("8.8.8.8", True),
        ("2001:4860:4860::8888", True),
    ],
)
def test_discovery_ssrf_ip_allowlist(ip_str: str, expected: bool) -> None:
    """Verify site-local IPv6, IPv4-mapped IPv6, CGNAT, and zone-ID SSRF defenses."""
    assert is_ip_allowed(ip_str) is expected


def test_discovery_extractor_csv_size_cap_and_xml_dtd_rejection() -> None:
    """Verify CSV 10 MiB cap and XML forbid_dtd=True guard in DocumentExtractor."""
    extractor = DocumentExtractor()
    huge_csv = b"Address;Name;Type\n" + (b"100;Reg;U16\n" * 900_000)
    assert len(huge_csv) > 10 * 1024 * 1024
    assert extractor._extract_csv(huge_csv) == []

    dtd_xml = b'<!DOCTYPE foo [<!ENTITY xxe "bar">]><modbus><reg address="1" name="V"/></modbus>'
    assert extractor._extract_xml(dtd_xml) == []


def test_discovery_orchestrator_fallback_to_second_source() -> None:
    """Verify WorkflowOrchestrator retries subsequent discovered candidates on fetch failure."""
    resolver = MagicMock()
    resolver.resolve.return_value = [
        IdentityCandidate(
            manufacturer="Chint",
            model_family="DTSU666",
            exact_model="DTSU666",
            category="Meter",
            confidence_score=0.95,
        )
    ]
    c1 = DocumentCandidate(
        source_url="https://bad.example/1.csv",
        title="Bad Source",
        publisher="Test",
        is_official_manufacturer=True,
        relevance_rank=1,
    )
    c2 = DocumentCandidate(
        source_url="https://good.example/2.csv",
        title="Good Source",
        publisher="Test",
        is_official_manufacturer=True,
        relevance_rank=2,
    )

    calls: list[str] = []

    class _FakeDiscovery:
        async def discover(self, _identity: IdentityCandidate) -> list[DocumentCandidate]:
            calls.append("discover")
            return [c1, c2]

    csv_payload = b"Address;Name;Type;Unit;Access\n1;Grid Voltage;U16;V;R\n"

    class _FakeFetcher:
        async def fetch(self, candidate: DocumentCandidate | str) -> FetchResult:
            url = candidate.source_url if isinstance(candidate, DocumentCandidate) else candidate
            calls.append(url)
            if url == c1.source_url:
                return FetchResult(
                    outcome=FetchOutcome.NETWORK_TIMEOUT,
                    final_url=url,
                    error_message="Timed out",
                )
            return FetchResult(
                outcome=FetchOutcome.SUCCESS,
                file_bytes=csv_payload,
                sha256="deadbeef" * 8,
                content_type="text/csv",
                final_url=url,
            )

    orch = WorkflowOrchestrator(
        resolver=resolver,
        discovery=_FakeDiscovery(),  # type: ignore[arg-type]
        fetcher=_FakeFetcher(),  # type: ignore[arg-type]
    )
    blocked = asyncio.run(orch.run("Chint DTSU666"))
    assert not blocked.success
    assert blocked.status == ValidationStatus.BLOCKED_ACCESS
    assert calls == []

    res = asyncio.run(orch.run("Chint DTSU666", allow_online=True))
    assert calls == ["discover", c1.source_url, c2.source_url]
    assert res.success is True
    assert res.status != ValidationStatus.NOT_FOUND
    assert res.document is not None and res.document.source_url == c2.source_url


def test_sunspec_types_standalone_124_and_model_123_scale_factors(tmp_path: Path) -> None:
    """Verify SunSpec acc32/acc64/float64 mappings, standalone Model 124, and Model 123 SF."""
    assert TYPE_MAPPING["acc32"] == "U32"
    assert TYPE_MAPPING["acc64"] == "U64"
    assert TYPE_MAPPING["float64"] == "F64"

    pics_124 = PICSDocument(
        manufacturer="Acme",
        model_name="BESS1",
        category="Battery",
        models={
            1: PICSModel(model_id=1, address=40002, length=66),
            124: PICSModel(model_id=124, address=40070, length=24),
        },
    )
    decision = SunSpecRelevanceEvaluator().evaluate(pics_doc=pics_124)
    assert decision.should_generate
    assert any(t.prefix == "BAT" and 124 in t.model_ids for t in decision.targets)

    # Model 123 WMaxLimPct resolves WMaxLimPct_SF = -2 -> 0.010000
    pics_123 = PICSDocument(
        manufacturer="Acme",
        model_name="Inv123",
        category="Inverter",
        models={
            1: PICSModel(model_id=1, address=40002, length=66),
            123: PICSModel(model_id=123, address=40070, length=24),
        },
        fixed_scale_factors={(123, "WMaxLimPct_SF"): -2},
    )
    tgt = SunSpecGenerationTarget(
        prefix="INV",
        manufacturer="Acme",
        model_name="Inv123",
        profile=SunSpecProfileGeneration.LEGACY,
        topology=SunSpecTopology.THREE_PHASE,
        model_ids=[1, 123],
    )
    gen = SunSpecDefinitionGenerator()
    res = gen.generate(tgt, output_dir=tmp_path, pics_doc=pics_123, force_overwrite=True)
    assert res.is_valid
    assert res.applied_fixed_scale_factors.get("123.WMaxLimPct") == pytest.approx(0.01)

    # Sentinel -32768 must NOT raise ValueError; falls back to dynamic SF
    pics_123.fixed_scale_factors[(123, "WMaxLimPct_SF")] = -32768
    res_sentinel = gen.generate(tgt, output_dir=tmp_path, pics_doc=pics_123, force_overwrite=True)
    assert res_sentinel.is_valid
    assert "123.WMaxLimPct_SF" in res_sentinel.dynamic_scale_factors


def test_goodwe_csv_formula_sanitization(tmp_path: Path) -> None:
    """Verify write_goodwe_csv neutralizes formula triggers and semicolons."""
    out = tmp_path / "INV_Goodwe_Test.csv"
    write_goodwe_csv(
        out,
        category="Inverter",
        manufacturer="GoodWe",
        model="=EVIL;Model",
        rows=[
            {
                "fc": "3",
                "address": "32080",
                "data_type": "I32",
                "name": "=SUM(A1);Power",
                "tag": "P_AC",
                "coef_a": 0.001,
                "coef_b": 0.0,
                "unit": "+kW",
                "action": "4",
            }
        ],
    )
    with out.open(encoding="utf-8", newline="") as fp:
        rows = list(csv.reader(fp, delimiter=";"))
    assert rows[0][3].startswith("'=")
    assert ";" not in rows[0][3]
    assert rows[1][5].startswith("'=")
    assert rows[1][9].startswith("'+")


def test_web_cors_csp_cache_clear_and_vc_hook(monkeypatch: pytest.MonkeyPatch) -> None:
    """Verify localhost-only CORS, strict CSP, _KNOWLEDGE_STATS_CACHE clear, and VC hook."""
    with TestClient(web_app.app) as client:
        ok_cors = client.options(
            "/api/health",
            headers={
                "Origin": "http://localhost:5173",
                "Access-Control-Request-Method": "GET",
            },
        )
        assert ok_cors.headers.get("access-control-allow-origin") == "http://localhost:5173"

        evil_cors = client.options(
            "/api/health",
            headers={
                "Origin": "https://evil.example",
                "Access-Control-Request-Method": "GET",
            },
        )
        assert "access-control-allow-origin" not in evil_cors.headers

        root_res = client.get("/")
        csp = root_res.headers.get("content-security-policy", "")
        assert "default-src 'self'" in csp
        assert "script-src 'self'" in csp
        assert "form-action 'self'" in csp
        assert "frame-ancestors 'none'" in csp

        library_cache._KNOWLEDGE_STATS_CACHE["dummy"] = (1, 2, {"total_mappings": 1})
        library_cache.clear_library_cache()
        assert "dummy" not in library_cache._KNOWLEDGE_STATS_CACHE

        fake_vc = MagicMock()
        fake_vc.log.return_value = [{"commit_id": "abc123", "message": "hooked"}]
        monkeypatch.setattr(web_app, "_get_version_control", lambda: fake_vc)
        ver_res = client.get("/api/versions")
        assert ver_res.status_code == 200
        assert ver_res.json() == [{"commit_id": "abc123", "message": "hooked"}]


def test_final_skeptic_regressions(tmp_path: Path) -> None:
    """Verify Final Skeptic fixes: _convert_document default gen_cls, STRING_W, Model 124, Excel merge."""
    import openpyxl

    from DefFileGenerator.core.types_and_addresses import validate_address
    from DefFileGenerator.extractors.excel import extract_from_excel
    from DefFileGenerator.webdynsun_ini import _parse_addr_and_meta
    from web.services.documents import _convert_document

    # 1. STRING_W / STRING_B / STRING_WB address validation + INI metadata
    assert validate_address("100_16", "STRING_W") is True
    assert validate_address("100", "STRING_W") is False
    parsed = _parse_addr_and_meta("100_16", "STRING_W")
    assert parsed == (100, 8, 9, 2, None, True)

    # 2. Standalone Model 124 populates detected_profiles
    pics_124 = PICSDocument(
        manufacturer="Acme",
        model_name="BESS1",
        category="Battery",
        models={
            1: PICSModel(model_id=1, address=40002, length=66),
            124: PICSModel(model_id=124, address=40070, length=24),
        },
    )
    decision = SunSpecRelevanceEvaluator().evaluate(pics_doc=pics_124)
    assert SunSpecProfileGeneration.LEGACY in decision.detected_profiles

    # 3. _convert_document works with default generator_cls=None
    src_csv = tmp_path / "map.csv"
    src_csv.write_text(
        "Address;Name;Type;Unit;Access\n100;Power;U16;W;R\n",
        encoding="utf-8",
    )
    out_csv = tmp_path / "out.csv"
    res = _convert_document(
        str(src_csv),
        str(out_csv),
        ".csv",
        "map.csv",
        "Acme",
        "M1",
        "Modbus",
        "Inverter",
        0,
        "",
        tag=False,
        sunspec_mode="off",
    )
    assert res["success"] is True
    assert res["register_count"] == 1

    # 4. Excel formula recovery succeeds when <mergeCell> extends past last <row>
    xlsx_path = tmp_path / "trailing_merge.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["Address", "Name", "Type"])
    ws.append([100, "=A2", "U16"])
    ws.merge_cells("A2:A5")
    wb.save(xlsx_path)

    tables = list(extract_from_excel(str(xlsx_path)))
    assert len(tables) == 1
    rows = list(tables[0])
    assert rows[0]["Address"] == 100
