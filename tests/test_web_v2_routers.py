"""Tests for Web Studio v2 modular routers, Batch Compiler, Quality Observatory, Diff Workbench, and Virtual Modbus Lab."""

from __future__ import annotations

import asyncio
import io
import threading
import zipfile
from pathlib import Path
from typing import Any
from unittest.mock import patch

import anyio
import pytest
from fastapi import HTTPException, UploadFile
from fastapi.testclient import TestClient

import web.app as web_app
from web.routers import (
    catalog_router,
    convert_router,
    inspector_router,
    lab_router,
    system_router,
    validation_router,
)
from web.routers.convert import convert_batch
from web.services import lab as lab_service

client = TestClient(web_app.app)


def test_router_modularization_and_legacy_symbols() -> None:
    """Verify web.app preserves historical symbols while mounting all 6 modular routers."""
    for router in (
        convert_router,
        catalog_router,
        validation_router,
        inspector_router,
        lab_router,
        system_router,
    ):
        assert len(router.routes) >= 2

    for sym in (
        "app",
        "clear_library_cache",
        "get_library_cache_stats",
        "_convert_document",
        "_validate_document",
        "_save_upload",
        "MAX_UPLOAD_BYTES",
        "MAX_WEB_REGISTERS",
        "run_server",
        "run_server_cli",
    ):
        assert hasattr(web_app, sym), f"Missing legacy symbol web.app.{sym}"


@pytest.mark.parametrize(
    ("filename", "content", "mime"),
    [
        (
            "regs.md",
            (
                b"| Address | Name | Type | Unit |\n"
                b"| --- | --- | --- | --- |\n"
                b"| 40001 | Active Power | U16 | W |\n"
            ),
            "text/markdown",
        ),
        (
            "regs.html",
            (
                b"<html><body><table>"
                b"<tr><th>Address</th><th>Name</th><th>Type</th><th>Unit</th></tr>"
                b"<tr><td>40001</td><td>Active Power</td><td>U16</td><td>W</td></tr>"
                b"</table></body></html>"
            ),
            "text/html",
        ),
        (
            "regs.yaml",
            (
                b"id: 701\nname: der_ac\n"
                b"points:\n"
                b"  - name: W\n    label: Active Power\n    type: int16\n    units: W\n    offset: 0\n"
            ),
            "application/yaml",
        ),
    ],
)
def test_convert_supports_extended_formats_and_export_targets(
    filename: str, content: bytes, mime: str
) -> None:
    """POST /api/convert accepts .md/.html/.yaml and exports multi-target backend artifacts."""
    resp = client.post(
        "/api/convert",
        files={"file": (filename, io.BytesIO(content), mime)},
        data={
            "manufacturer": "TestVendor",
            "model": "Extended1",
            "category": "Inverter",
            "sunspec_mode": "off",
            "emit_classic_ini": "true",
            "export_targets": "home_assistant,telegraf",
        },
    )
    assert resp.status_code == 200, resp.text
    data = resp.json()
    assert data["success"] is True
    assert data["is_valid"] is True
    assert data["register_count"] >= 1
    assert data["scorecard"] is not None
    assert data["scorecard"]["score"] > 0
    assert data["ini_content"] is not None
    assert data["packing_breakdown"] is not None
    assert data["packing_breakdown"]["request_count"] >= 1
    assert "home_assistant" in data["exported_targets"]
    assert "telegraf" in data["exported_targets"]


def test_convert_docx_format() -> None:
    """POST /api/convert extracts register tables from .docx OOXML documents."""
    buf = io.BytesIO()
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body><w:tbl>"
        "<w:tr><w:tc><w:p><w:r><w:t>Address</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Name</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Type</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Unit</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>40001</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Active Power</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>U16</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>W</w:t></w:r></w:p></w:tc></w:tr>"
        "</w:tbl></w:body></w:document>"
    )
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("word/document.xml", doc_xml)
    buf.seek(0)

    resp = client.post(
        "/api/convert",
        files={
            "file": (
                "manual.docx",
                buf,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        },
        data={"manufacturer": "DocxMfg", "model": "DocxModel", "sunspec_mode": "off"},
    )
    assert resp.status_code == 200, resp.text
    assert resp.json()["register_count"] == 1


def test_convert_rejects_unknown_export_target() -> None:
    """POST /api/convert rejects unknown backend target names with HTTP 400."""
    resp = client.post(
        "/api/convert",
        files={"file": ("map.csv", io.BytesIO(b"Address,Name,Type\n0,Power,U16\n"), "text/csv")},
        data={"export_targets": "nonexistent_backend"},
    )
    assert resp.status_code == 400


def test_convert_batch_compiler_and_bounds() -> None:
    """POST /api/convert/batch compiles multiple files and enforces file-count/size bounds."""
    csv_a = b"Address,Name,Type,Unit\n40001,Active Power,U16,W\n"
    csv_b = b"Address,Name,Type,Unit\n40002,Grid Voltage,U16,V\n"
    resp = client.post(
        "/api/convert/batch",
        files=[
            ("files", ("device_a.csv", io.BytesIO(csv_a), "text/csv")),
            ("files", ("device_b.csv", io.BytesIO(csv_b), "text/csv")),
        ],
        data={"manufacturer": "BatchMfg", "sunspec_mode": "off", "emit_classic_ini": "true"},
    )
    assert resp.status_code == 200, resp.text
    data = resp.json()
    assert data["success"] is True
    assert data["total_files"] == 2
    assert data["succeeded"] == 2
    assert data["failed"] == 0
    assert data["results"][0]["output_filename"] != data["results"][1]["output_filename"]
    assert data["results"][0]["scorecard"]["score"] > 0

    # Mixed valid + unsupported file reports per-file error without crashing batch
    mixed = client.post(
        "/api/convert/batch",
        files=[
            ("files", ("good.csv", io.BytesIO(csv_a), "text/csv")),
            ("files", ("bad.exe", io.BytesIO(b"MZ"), "application/octet-stream")),
        ],
    )
    assert mixed.status_code == 200
    mdata = mixed.json()
    assert mdata["succeeded"] == 1
    assert mdata["failed"] == 1
    assert mdata["results"][1]["success"] is False

    # Exceeding MAX_BATCH_FILES (20) returns 413
    too_many = [("files", (f"f{i}.csv", io.BytesIO(csv_a), "text/csv")) for i in range(21)]
    resp_many = client.post("/api/convert/batch", files=too_many)
    assert resp_many.status_code == 413

    # Exceeding total MAX_UPLOAD_BYTES returns 413
    with patch.object(web_app, "MAX_UPLOAD_BYTES", 32):
        resp_big = client.post(
            "/api/convert/batch",
            files=[
                ("files", ("a.csv", io.BytesIO(csv_a), "text/csv")),
                ("files", ("b.csv", io.BytesIO(csv_b), "text/csv")),
            ],
        )
        assert resp_big.status_code == 413


def test_inspector_and_revalidate_include_scorecard_and_packing() -> None:
    """Inspect and Revalidate endpoints return live QualityScorecard and Classic .ini packing breakdown."""
    inspect_resp = client.get(
        "/api/library/MET_Shelly_Pro_3EM_Generic.csv/inspect",
        params={
            "source": "production",
            "relative_path": "Shelly/Pro_3EM/WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv",
        },
    )
    assert inspect_resp.status_code == 200
    idata = inspect_resp.json()
    assert idata["scorecard"] is not None
    assert idata["scorecard"]["score"] > 0
    assert idata["packing_breakdown"] is not None
    assert idata["packing_breakdown"]["request_count"] >= 1
    assert 0.0 <= idata["packing_breakdown"]["packing_efficiency_pct"] <= 100.0

    reval_resp = client.post(
        "/api/definition/revalidate",
        json={
            "filename": "INV_Lab_Unit.csv",
            "protocol": "Modbus",
            "category": "Inverter",
            "manufacturer": "Lab",
            "model": "Unit",
            "registers": idata["registers"][:3],
            "auto_tag": False,
        },
    )
    assert reval_resp.status_code == 200
    rdata = reval_resp.json()
    assert rdata["scorecard"] is not None
    assert rdata["packing_breakdown"] is not None


def test_catalog_quality_observatory_and_diff_workbench() -> None:
    """GET /api/catalog/quality and POST /api/catalog/diff work safely with containment."""
    q_resp = client.get("/api/catalog/quality", params={"source": "production", "limit": 5})
    assert q_resp.status_code == 200, q_resp.text
    qdata = q_resp.json()
    assert qdata["success"] is True
    assert qdata["total_definitions"] == 5
    assert len(qdata["entries"]) == 5
    assert 0.0 <= qdata["average_score"] <= 100.0
    assert client.get("/api/catalog/quality", params={"limit": 0}).status_code == 400

    # Diff between two inline CSVs
    csv_left = (
        "Modbus;Inverter;Lab;M1;;;;;;;\r\n"
        "1;3;100;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n"
        "2;3;101;U16;;Old Signal;OLD;1.000000;0.000000;V;4\r\n"
    )
    csv_right = (
        "Modbus;Inverter;Lab;M1;;;;;;;\r\n"
        "1;3;100;U16;;Active Power;P_AC;0.100000;0.000000;kW;4\r\n"
        "2;3;102;U16;;New Signal;NEW;1.000000;0.000000;A;4\r\n"
    )
    diff_resp = client.post(
        "/api/catalog/diff",
        json={"left_csv": csv_left, "right_csv": csv_right},
    )
    assert diff_resp.status_code == 200
    ddata = diff_resp.json()
    assert ddata["summary"]["modified"] == 1
    assert ddata["summary"]["removed"] == 1
    assert ddata["summary"]["added"] == 1

    # Traversal filename in diff is rejected
    bad_diff = client.post(
        "/api/catalog/diff",
        json={
            "left_source": "production",
            "left_filename": "../pyproject.toml",
            "right_csv": csv_right,
        },
    )
    assert bad_diff.status_code in (400, 404)


def test_virtual_modbus_lab_loopback_and_fault_injection() -> None:
    """GET /api/lab/fault-modes and POST /api/lab/simulate run strictly on 127.0.0.1 loopback."""
    modes_resp = client.get("/api/lab/fault-modes")
    assert modes_resp.status_code == 200
    mode_names = {m["mode"] for m in modes_resp.json()["modes"]}
    assert {"none", "timeout", "illegal_data_address", "endian_swap_fault"}.issubset(mode_names)

    # Clean loopback on production catalog entry
    clean_resp = client.post(
        "/api/lab/simulate",
        json={
            "source": "production",
            "filename": "MET_Shelly_Pro_3EM_Generic.csv",
            "relative_path": "Shelly/Pro_3EM/WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv",
            "unit_id": 1,
            "max_registers": 30,
            "verify_ini": True,
        },
    )
    assert clean_resp.status_code == 200, clean_resp.text
    cdata = clean_resp.json()
    assert cdata["passed"] is True
    assert cdata["host"] == "127.0.0.1"
    assert cdata["port"] > 0
    assert cdata["csv_signals_verified"] > 0
    assert cdata["ini_signals_verified"] > 0
    assert len(cdata["sample_values"]) > 0

    # Fault injection on inline CSV
    inline_csv = (
        "Modbus;Inverter;Lab;Sim;;;;;;;\r\n"
        "1;3;40001;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n"
    )
    fault_resp = client.post(
        "/api/lab/simulate",
        json={
            "csv_content": inline_csv,
            "unit_id": 1,
            "max_registers": 10,
            "verify_ini": False,
            "fault": {"mode": "illegal_data_address", "fc": 3, "address": 40001},
        },
    )
    assert fault_resp.status_code == 200
    fdata = fault_resp.json()
    assert fdata["passed"] is False
    assert fdata["fault_mode"] == "illegal_data_address"
    assert len(fdata["fault_events"]) >= 1
    assert len(fdata["mismatches"]) >= 1

    # Invalid bounds / traversal rejected
    assert (
        client.post("/api/lab/simulate", json={"csv_content": inline_csv, "unit_id": 0}).status_code
        == 400
    )
    assert (
        client.post(
            "/api/lab/simulate", json={"csv_content": inline_csv, "max_registers": 999}
        ).status_code
        == 400
    )
    assert (
        client.post(
            "/api/lab/simulate", json={"source": "production", "filename": "../secret.csv"}
        ).status_code
        == 400
    )
    assert (
        client.post(
            "/api/lab/simulate", json={"csv_content": inline_csv, "fault": {"mode": "bogus"}}
        ).status_code
        == 400
    )


def test_read_root_honors_web_app_static_dir_patch(tmp_path: Path) -> None:
    """GET / resolves static_dir via web.app override and returns JSON fallback when missing."""
    missing_dir = tmp_path / "missing_static"
    with patch("web.app.static_dir", str(missing_dir)):
        resp = client.get("/")
        assert resp.status_code == 200
        assert resp.json() == {
            "message": "WebdynSunPM API server running. Frontend assets not found."
        }

    custom_dir = tmp_path / "custom_static"
    custom_dir.mkdir()
    (custom_dir / "index.html").write_text(
        "<html><body>Custom Studio</body></html>", encoding="utf-8"
    )
    with patch("web.app.static_dir", str(custom_dir)):
        resp_html = client.get("/")
        assert resp_html.status_code == 200
        assert "Custom Studio" in resp_html.text


def test_convert_batch_closes_all_uploads_on_mid_batch_413_and_uses_async_io(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """convert_batch uses anyio async file I/O and closes every UploadFile handle on mid-batch 413."""
    csv_payload = b"Address,Name,Type,Unit\n40001,Active Power,U16,W\n"
    uploads: list[UploadFile] = []
    close_counts: list[int] = []

    class TrackedUploadFile(UploadFile):
        def __init__(self, idx: int, *, fail_close: bool = False) -> None:
            super().__init__(filename=f"item_{idx}.csv", file=io.BytesIO(csv_payload))
            self._idx = idx
            self._fail_close = fail_close

        async def close(self) -> None:
            close_counts[self._idx] += 1
            await super().close()
            if self._fail_close:
                raise RuntimeError("Simulated close failure")

    for i in range(4):
        close_counts.append(0)
        uploads.append(TrackedUploadFile(i, fail_close=(i == 2)))

    open_file_calls: list[str] = []
    real_open_file = anyio.open_file

    async def spy_open_file(path: str | Path, *args: object, **kwargs: object) -> object:
        open_file_calls.append(str(path))
        return await real_open_file(path, *args, **kwargs)  # type: ignore[arg-type]

    mkdir_calls: list[str] = []
    real_mkdir = anyio.Path.mkdir

    async def spy_mkdir(self: anyio.Path, *args: object, **kwargs: object) -> None:
        mkdir_calls.append(str(self))
        await real_mkdir(self, *args, **kwargs)  # type: ignore[arg-type]

    calling_thread_id = threading.get_ident()
    write_thread_ids: list[int] = []
    real_run_sync = anyio.to_thread.run_sync

    async def spy_run_sync(func: Any, *args: Any, **kwargs: Any) -> Any:
        if getattr(func, "__name__", "") == "write":

            def _tracked(*a: Any, **kw: Any) -> Any:
                write_thread_ids.append(threading.get_ident())
                return func(*a, **kw)

            return await real_run_sync(_tracked, *args, **kwargs)
        return await real_run_sync(func, *args, **kwargs)

    monkeypatch.setattr(anyio, "open_file", spy_open_file)
    monkeypatch.setattr(anyio.Path, "mkdir", spy_mkdir)
    monkeypatch.setattr(anyio.to_thread, "run_sync", spy_run_sync)
    monkeypatch.setattr(web_app, "MAX_UPLOAD_BYTES", len(csv_payload) + 10)

    async def _run() -> None:
        with pytest.raises(HTTPException) as exc_info:
            await convert_batch(
                files=uploads,
                manufacturer="Manufacturer",
                model="Model",
                protocol="Modbus",
                category="Inverter",
                address_offset=0,
                forced_write="",
                tag=True,
                sunspec_mode="off",
                sunspec_base=40000,
                sunspec_ports=0,
                address_convention="none",
                byte_order="",
                sort_registers=False,
                deduplicate_policy="warn",
                canonicalize_units=False,
                extract_units_from_name=False,
                emit_classic_ini=False,
                verify_loopback=False,
                enable_ocr=False,
            )
        assert exc_info.value.status_code == 413

    asyncio.run(_run())

    assert len(open_file_calls) >= 2
    assert len(mkdir_calls) >= 1
    assert len(write_thread_ids) >= 1
    assert all(tid != calling_thread_id for tid in write_thread_ids)
    assert close_counts == [1, 1, 1, 1]
    assert all(u.file.closed for u in uploads)


def test_quality_cache_bounded_lru_and_deleted_path_pruning(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """_QUALITY_CACHE enforces bounded LRU eviction under MAX_QUALITY_CACHE_ENTRIES and prunes deleted files."""
    import os

    sample_csv = (
        "Modbus;Inverter;Lab;M1;;;;;;;\r\n1;3;100;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n"
    )
    dir_a = tmp_path / "cat_a"
    dir_b = tmp_path / "cat_b"
    dir_a.mkdir()
    dir_b.mkdir()

    paths_a = []
    for idx in range(1, 5):
        p = dir_a / f"INV_Lab_M{idx}.csv"
        p.write_text(sample_csv, encoding="utf-8", newline="")
        paths_a.append(p)
    path_b = dir_b / "INV_Lab_M5.csv"
    path_b.write_text(sample_csv, encoding="utf-8", newline="")

    def _cache_key(p: Path) -> str:
        return os.path.normcase(os.path.realpath(str(p)))

    lab_service.clear_quality_cache()
    monkeypatch.setattr(lab_service, "MAX_QUALITY_CACHE_ENTRIES", 4)
    try:
        res_a = lab_service.compute_catalog_quality(
            dir_a, catalog_label="cat_a", source_name="production"
        )
        assert res_a["total_definitions"] == 4
        assert len(lab_service._QUALITY_CACHE) == 4

        # Hit M1 to promote it to MRU -> LRU becomes M2
        lab_service.compute_catalog_quality(
            dir_a, catalog_label="cat_a", source_name="production", limit=1
        )
        assert len(lab_service._QUALITY_CACHE) == 4

        # Inserting M5 from dir_b evicts M2 (least recently used), retaining M1, M3, M4, M5
        res_b = lab_service.compute_catalog_quality(
            dir_b, catalog_label="cat_b", source_name="production"
        )
        assert res_b["total_definitions"] == 1
        assert len(lab_service._QUALITY_CACHE) == 4
        assert _cache_key(paths_a[1]) not in lab_service._QUALITY_CACHE
        assert _cache_key(paths_a[0]) in lab_service._QUALITY_CACHE
        assert _cache_key(paths_a[2]) in lab_service._QUALITY_CACHE
        assert _cache_key(paths_a[3]) in lab_service._QUALITY_CACHE
        assert _cache_key(path_b) in lab_service._QUALITY_CACHE

        # Deleting M1 from dir_a prunes its stale cache key during catalog scan
        paths_a[0].unlink()
        res_a_after = lab_service.compute_catalog_quality(
            dir_a, catalog_label="cat_a", source_name="production"
        )
        assert res_a_after["total_definitions"] == 3
        assert _cache_key(paths_a[0]) not in lab_service._QUALITY_CACHE
    finally:
        lab_service.clear_quality_cache()


def test_convert_parity_with_definition_compiler_and_unrepresentable_swap_rejection(
    tmp_path: Path,
) -> None:
    """POST /api/convert matches DefinitionCompiler output/scorecard and rejects unrepresentable Classic swaps."""
    from DefFileGenerator.core.compiler import CompileOptions, DefinitionCompiler

    raw_csv = (
        "Address,Name,Type,Unit,Factor,Access\n"
        "40001,Active Power,U32,W,1,R\n"
        "40003,Grid Voltage,U16,V,0.1,R\n"
        "40005,Grid Frequency,U16,Hz,0.01,R\n"
    )
    src_path = tmp_path / "parity.csv"
    src_path.write_text(raw_csv, encoding="utf-8")

    compiled = DefinitionCompiler().compile_file(
        src_path,
        CompileOptions(
            manufacturer="ParityMfg",
            model="ParityMod",
            protocol="Modbus",
            category="Inverter",
            address_convention="modicon5",
            byte_order="CDAB",
            sort_registers=True,
            canonicalize_units=True,
            emit_classic_ini=True,
        ),
    )

    resp = client.post(
        "/api/convert",
        files={"file": ("parity.csv", io.BytesIO(raw_csv.encode("utf-8")), "text/csv")},
        data={
            "manufacturer": "ParityMfg",
            "model": "ParityMod",
            "protocol": "Modbus",
            "category": "Inverter",
            "address_convention": "modicon5",
            "byte_order": "CDAB",
            "sort_registers": "true",
            "canonicalize_units": "true",
            "emit_classic_ini": "true",
            "sunspec_mode": "off",
        },
    )
    assert resp.status_code == 200, resp.text
    body = resp.json()
    assert "Grid Voltage;U_AC_L1L2;" in body["csv_content"]
    assert body["csv_content"] == compiled.csv_content
    assert body["ini_content"] == compiled.ini_content
    assert body["scorecard"] == compiled.scorecard.to_dict()
    assert body["scorecard"]["score"] == 97
    assert body["scorecard"]["grade"] == "A+"
    assert body["scorecard"]["metrics"]["canonical_tag_pct"] == 100.0

    # Non-native 16/32-bit swaps (e.g. BADC -> U32_B) must be rejected when emit_classic_ini=true
    bad_resp = client.post(
        "/api/convert",
        files={"file": ("parity.csv", io.BytesIO(raw_csv.encode("utf-8")), "text/csv")},
        data={
            "manufacturer": "ParityMfg",
            "model": "ParityMod",
            "protocol": "Modbus",
            "category": "Inverter",
            "address_convention": "modicon5",
            "byte_order": "BADC",
            "emit_classic_ini": "true",
            "sunspec_mode": "off",
        },
    )
    assert bad_resp.status_code == 400
    assert "byte swaps" in bad_resp.json()["detail"].lower()


def test_parse_ini_packing_breakdown_var_type_9_and_large_request_totals() -> None:
    """parse_ini_packing_breakdown handles varType=9 widths and aggregates totals across >250 requests."""
    from DefFileGenerator.webdynsun_ini import analyze_webdynsun_ini
    from web.services.documents import parse_ini_packing_breakdown

    # Synthetic INI with 260 requests including multi-word varType=9 string and write request
    req_lines = []
    var_lines = []
    for idx in range(1, 261):
        start_addr = idx * 10
        if idx == 1:
            req_lines.append(f"{idx};Req{idx};3;0;{start_addr};8;1;2;;")
            var_lines.append(f"{idx};{idx};Serial;9;2;1;;;1;0;;4")
        elif idx == 2:
            req_lines.append(f"{idx};Req{idx};3;6;{start_addr};1;1;1;;")
            var_lines.append(f"{idx};{idx};Cmd;3;2;1;;;1;0;;1")
        else:
            req_lines.append(f"{idx};Req{idx};3;0;{start_addr};1;1;2;;")
            var_lines.append(f"{idx};{idx};Sig{idx};3;2;1;;;1;0;;4")

    synth_ini = (
        "Modbus_RequestsTables={\n"
        + "\n".join(req_lines)
        + "\n}\nModbus_VariablesTables={\n"
        + "\n".join(var_lines)
        + "\n}\n"
    )
    expected = analyze_webdynsun_ini(synth_ini)
    breakdown = parse_ini_packing_breakdown(synth_ini)

    assert breakdown["request_count"] == 260
    assert len(breakdown["blocks"]) == 250
    assert breakdown["read_requests"] == expected["read_requests"] == 259
    assert breakdown["write_requests"] == expected["write_requests"] == 1
    assert breakdown["variable_count"] == expected["variable_count"] == 260
    assert breakdown["total_words_polled"] == expected["total_words_polled"] == 267
    assert breakdown["used_words"] == expected["used_words"] == 267
    assert breakdown["gap_words"] == 0
    assert breakdown["packing_efficiency_pct"] == expected["packing_efficiency_pct"] == 100.0
    assert breakdown["blocks"][0]["used_words"] == 8
    assert breakdown["blocks"][0]["variables"][0]["reg_count"] == 8

    # Production INI parity checks (varType=9 & >250 requests)
    repo_root = Path(__file__).resolve().parents[1]
    for rel in (
        "production/ABB/B21_B23_B24/WebdynSun/MET_ABB_B21_B23_B24_Generic.ini",
        "production/ABB/LM1_SunSpec/WebdynSun/INV_ABB_LM1_SunSpec_Generic.ini",
    ):
        ini_text = (repo_root / rel).read_text(encoding="utf-8-sig")
        ana = analyze_webdynsun_ini(ini_text)
        brk = parse_ini_packing_breakdown(ini_text)
        assert brk["request_count"] == ana["request_count"]
        assert brk["variable_count"] == ana["variable_count"]
        assert brk["total_words_polled"] == ana["total_words_polled"]
        assert brk["used_words"] == ana["used_words"]
        assert brk["packing_efficiency_pct"] == ana["packing_efficiency_pct"]


def test_inspector_and_catalog_quality_parity_with_companion_ini(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """/inspect uses companion .ini on disk (matching /catalog/quality) and falls back to CSV packing when absent."""
    from DefFileGenerator.project_layout import ProjectLayout

    ins_resp = client.get(
        "/api/library/MET_ABB_B21_B23_B24_Generic.csv/inspect",
        params={
            "source": "production",
            "relative_path": "ABB/B21_B23_B24/WebdynSunPM/MET_ABB_B21_B23_B24_Generic.csv",
        },
    )
    assert ins_resp.status_code == 200, ins_resp.text
    ins_data = ins_resp.json()

    qual_resp = client.get("/api/catalog/quality", params={"source": "production"})
    assert qual_resp.status_code == 200, qual_resp.text
    q_abb = next(
        entry
        for entry in qual_resp.json()["entries"]
        if entry["filename"] == "MET_ABB_B21_B23_B24_Generic.csv"
    )
    assert ins_data["scorecard"]["score"] == q_abb["score"]
    assert ins_data["scorecard"]["grade"] == q_abb["grade"]
    assert ins_data["scorecard"]["dimensions"] == q_abb["dimensions"]
    assert (
        ins_data["scorecard"]["metrics"]["ini_packing_efficiency_pct"]
        == q_abb["ini_packing_efficiency_pct"]
        == 100.0
    )
    assert ins_data["packing_breakdown"]["used_words"] == 155
    assert ins_data["packing_breakdown"]["packing_efficiency_pct"] == 100.0

    # Fallback to CSV packing when no companion .ini exists on disk
    solo_dir = tmp_path / "production" / "SoloMfg" / "SoloMod" / "WebdynSunPM"
    solo_dir.mkdir(parents=True)
    (tmp_path / "Definitions").mkdir(parents=True)
    solo_csv = solo_dir / "INV_SoloMfg_SoloMod.csv"
    solo_csv.write_bytes(
        b"Modbus;Inverter;SoloMfg;SoloMod;;;;;;;\r\n"
        b"1;3;100;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n"
    )
    monkeypatch.setattr(web_app, "_library_layout", lambda: ProjectLayout(tmp_path))
    solo_ins = client.get(
        "/api/library/INV_SoloMfg_SoloMod.csv/inspect",
        params={
            "source": "production",
            "relative_path": "SoloMfg/SoloMod/WebdynSunPM/INV_SoloMfg_SoloMod.csv",
        },
    )
    assert solo_ins.status_code == 200, solo_ins.text
    solo_data = solo_ins.json()
    assert solo_data["packing_breakdown"] is not None
    assert solo_data["packing_breakdown"]["request_count"] == 1
    assert solo_data["scorecard"]["metrics"]["ini_packing_efficiency_pct"] == 100.0


def test_virtual_lab_rejects_non_finite_and_none_delay_s() -> None:
    """Virtual Lab validates delay_s finity and type regardless of fault_mode."""
    import json

    inline_csv = (
        "Modbus;Inverter;Lab;Sim;;;;;;;\r\n"
        "1;3;40001;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n"
    )
    for bad_delay in ("NaN", "Infinity", "-Infinity"):
        raw_body = (
            f'{{"csv_content": {json.dumps(inline_csv)}, '
            f'"fault": {{"mode": "none", "delay_s": {bad_delay}}}}}'
        )
        resp = client.post(
            "/api/lab/simulate",
            content=raw_body,
            headers={"Content-Type": "application/json"},
        )
        assert resp.status_code == 400, f"Expected 400 for delay_s={bad_delay}, got {resp.text}"

    with pytest.raises(HTTPException) as exc_info:
        lab_service.run_virtual_lab_simulation(
            csv_content=inline_csv,
            fault_spec={"mode": "none", "delay_s": None},
        )
    assert exc_info.value.status_code == 400


def test_mixed_classic_conversion_keeps_64_bit_register() -> None:
    source = b"Address,Name,Type,Factor,Unit\n100,Energy,U64,1,Wh\n104,Status,U32_W,1,\n"
    response = client.post(
        "/api/convert",
        files={"file": ("registers.csv", source, "text/csv")},
        data={"emit_classic_ini": "true", "verify_loopback": "true"},
    )
    assert response.status_code == 200, response.text
    result = response.json()
    assert result["ini_stats"]["split64_count"] == 1
    assert result["ini_stats"]["skipped_count"] == 0
    assert result["loopback"]["ini_signals_verified"] == 2


def test_unrepresentable_classic_target_fails_entire_web_export() -> None:
    response = client.post(
        "/api/convert",
        files={"file": ("registers.csv", b"Address,Name,Type\n12,Power,F32_B\n", "text/csv")},
        data={"export_targets": "ir_json,webdyn_classic"},
    )
    assert response.status_code == 400
    assert "webdyn_classic" in response.json()["detail"]
    assert "cannot represent" in response.json()["detail"]


def test_failed_loopback_prevents_successful_web_export() -> None:
    with patch(
        "DefFileGenerator.virtual_lab.modbus_sim.verify_definition_loopback",
        return_value={"passed": False, "mismatches": ["INI Status: expected 44, got 0"]},
    ):
        response = client.post(
            "/api/convert",
            files={"file": ("registers.csv", b"Address,Name,Type\n12,Status,U16\n", "text/csv")},
            data={"emit_classic_ini": "true", "verify_loopback": "true"},
        )
    assert response.status_code == 400
    assert "loopback" in response.json()["detail"]


def test_lab_and_csv_preview_account_for_both_classic_halves() -> None:
    from web.services.documents import compute_ini_packing_breakdown_from_csv

    text = (
        "Modbus;Meter;Lab;M;;;;;;;\r\n"
        "1;3;10;U64;;Energy;;1;0;Wh;4\r\n"
        "2;3;14;U32_W;;Counter;;1;0;;4\r\n"
    )
    response = client.post("/api/lab/simulate", json={"csv_content": text, "verify_ini": True})
    assert response.status_code == 200, response.text
    result = response.json()
    assert result["passed"] is True
    assert result["ini_signals_verified"] == result["csv_signals_verified"] == 2
    breakdown = compute_ini_packing_breakdown_from_csv(text)
    assert breakdown is not None
    assert breakdown["variable_count"] == 3
    assert breakdown["used_words"] == 6
    assert breakdown["skipped_count"] == 0


def test_lab_never_downgrades_a_requested_ini_check_to_csv_only() -> None:
    from web.services.documents import compute_ini_packing_breakdown_from_csv

    text = "Modbus;Meter;Lab;M;;;;;;;\r\n1;3;10;F32_B;;Power;;1;0;W;4\r\n"
    response = client.post("/api/lab/simulate", json={"csv_content": text, "verify_ini": True})
    assert response.status_code == 400
    assert "Classic" in response.json()["detail"]
    assert compute_ini_packing_breakdown_from_csv(text) is None
    csv_only = client.post("/api/lab/simulate", json={"csv_content": text, "verify_ini": False})
    assert csv_only.status_code == 200
    assert csv_only.json()["passed"] is True
