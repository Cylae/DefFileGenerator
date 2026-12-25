"""Tests for Web Studio v2 modular routers, Batch Compiler, Quality Observatory, Diff Workbench, and Virtual Modbus Lab."""

from __future__ import annotations

import io
import zipfile
from unittest.mock import patch

import pytest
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
