"""Tests for Web Studio Wave 1 endpoints: Wiring Diagram Viewer, Companion .ini Inspector, and Paired ZIP Bundle."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

import web.app as web_app
from DefFileGenerator.project_layout import ProjectLayout
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

client = TestClient(web_app.app)

PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"
SHELLY_FILENAME = "MET_Shelly_Pro_3EM_Generic.csv"
SHELLY_REL_PATH = "Shelly/Pro_3EM/WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv"


def test_legacy_production_selection_resolves_a_unique_categorized_definition(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    layout = ProjectLayout(tmp_path)
    monkeypatch.setattr(web_app, "_library_layout", lambda: layout)
    filename = "MET_Acme_Test_Meter_A_Generic.csv"
    legacy_path = f"Acme_Test/Meter_A/WebdynSunPM/{filename}"
    categorized_path = f"Acme_Test/Meter/Meter_A/WebdynSunPM/{filename}"
    definition = layout.production / categorized_path
    content = b"Modbus;Meter;Acme Test;Meter A;;;;;;;\r\n1;3;10;U16;;Power;;1;0;W;4\r\n"
    definition.parent.mkdir(parents=True)
    definition.write_bytes(content)
    other_source = layout.definitions / legacy_path
    other_source.parent.mkdir(parents=True)
    other_source.write_bytes(content.replace(b"Power", b"From definitions"))

    images = layout.root / "docs" / "images"
    range_images = images / "ranges"
    range_images.mkdir(parents=True)
    legacy_diagram = web_app._range_wiring_filename(Path(legacy_path))
    (range_images / legacy_diagram).write_bytes(PNG_SIGNATURE)
    monkeypatch.setattr(web_app, "_wiring_images_root", lambda: images)

    [item] = client.get("/api/library", params={"source": "production"}).json()
    assert (item["manufacturer"], item["model"], item["relative_path"]) == (
        "Acme_Test",
        "Meter_A",
        categorized_path,
    )
    route = f"/api/library/{filename}"
    legacy_params = {"source": "production", "relative_path": legacy_path}
    categorized_params = {"source": "production", "relative_path": categorized_path}

    for params in (legacy_params, categorized_params):
        response = client.get(route, params=params)
        assert response.status_code == 200
        assert response.content == content
    wiring = client.get(f"{route}/wiring", params=categorized_params)
    assert wiring.json()["range_image_filename"] == legacy_diagram

    for wrong_path in (
        legacy_path.replace(filename, filename.lower()),
        legacy_path.replace("Meter_A/", "Wrong_Range/"),
    ):
        wrong_filename = wrong_path.rsplit("/", 1)[-1]
        response = client.get(
            f"/api/library/{wrong_filename}",
            params={"source": "production", "relative_path": wrong_path},
        )
        assert response.status_code == 404

    other = layout.production / categorized_path.replace("/Meter/", "/Other/")
    other.parent.mkdir(parents=True)
    other.write_bytes(content.replace(b"Power", b"Ambiguous"))
    assert client.get(route, params=legacy_params).status_code == 409
    assert client.get(route, params=categorized_params).content == content
    wiring = client.get(f"{route}/wiring", params=categorized_params)
    assert wiring.json()["range_image_filename"] is None
    assert (
        b"From definitions"
        in client.get(route, params={**legacy_params, "source": "definitions"}).content
    )


def test_list_wiring_plates_catalog() -> None:
    """GET /api/wiring/plates lists all 21 HD CAD wiring plates with valid URLs."""
    resp = client.get("/api/wiring/plates")
    assert resp.status_code == 200
    data = resp.json()
    assert data["success"] is True
    assert data["count"] == 21
    assert len(data["plates"]) == 21
    filenames = {item["filename"] for item in data["plates"]}
    assert "wiring_webdynsunpm_commissioning_master_matrix.png" in filenames
    assert "wiring_evse_smartmeters_io_ct_safety.png" in filenames
    for item in data["plates"]:
        assert item["title"]
        assert item["category"]
        assert item["image_url"] == f"/api/wiring/image/plate/{item['filename']}"


def test_get_wiring_image_plate_serves_valid_png_and_cache_header() -> None:
    """GET /api/wiring/image/plate/<name> streams PNG bytes with Cache-Control."""
    resp = client.get("/api/wiring/image/plate/wiring_webdynsunpm_commissioning_master_matrix.png")
    assert resp.status_code == 200
    assert resp.headers["content-type"].startswith("image/png")
    assert "max-age=3600" in resp.headers.get("cache-control", "")
    assert resp.content.startswith(PNG_SIGNATURE)


def test_get_wiring_image_rejects_traversal_and_invalid_inputs() -> None:
    """Hostile filenames, non-PNG extensions, and unknown kinds are strictly rejected."""
    for bad_url in (
        "/api/wiring/image/plate/..%2F..%2Fpyproject.toml",
        "/api/wiring/image/plate/..png",
        "/api/wiring/image/plate/app.py",
        "/api/wiring/image/plate/bad%20name.png",
        "/api/wiring/image/range/..%2Fwiring_webdynsunpm_rs485_pinout.png",
    ):
        resp = client.get(bad_url)
        assert resp.status_code in (400, 404), f"Unexpected {resp.status_code} for {bad_url}"

    missing = client.get("/api/wiring/image/range/nonexistent_diagram_0000000000.png")
    assert missing.status_code == 404

    invalid_kind = client.get("/api/wiring/image/unknown/foo.png")
    assert invalid_kind.status_code == 422


def test_library_wiring_endpoint_returns_matching_plates_and_handles_local_ranges(
    tmp_path: Path, monkeypatch
) -> None:
    """GET /api/library/{filename}/wiring returns HD plates and serves local range PNGs when present."""
    resp = client.get(
        f"/api/library/{SHELLY_FILENAME}/wiring",
        params={"source": "production", "relative_path": SHELLY_REL_PATH},
    )
    assert resp.status_code == 200
    data = resp.json()
    assert data["success"] is True
    assert data["filename"] == SHELLY_FILENAME
    assert data["has_range_diagram"] is False
    assert data["range_image_url"] is None

    plate_names = [plate["filename"] for plate in data["hd_plates"]]
    assert "wiring_evse_smartmeters_io_ct_safety.png" in plate_names
    assert "wiring_webdynsunpm_commissioning_master_matrix.png" in plate_names

    # Verify /api/wiring/image/range/<name> serves valid PNG when generated locally under docs/images/ranges/
    ranges_dir = tmp_path / "ranges"
    ranges_dir.mkdir(parents=True)
    fake_png = ranges_dir / "Shelly__Pro_3EM__abc123.png"
    fake_png.write_bytes(PNG_SIGNATURE + b"IEND")
    monkeypatch.setattr(web_app, "_wiring_images_root", lambda: tmp_path)
    img_resp = client.get("/api/wiring/image/range/Shelly__Pro_3EM__abc123.png")
    assert img_resp.status_code == 200
    assert img_resp.content.startswith(PNG_SIGNATURE)


def test_library_companion_ini_endpoint_parses_tables_for_production_entry() -> None:
    """GET /api/library/{filename}/companion-ini verifies and parses Classic .ini tables."""
    resp = client.get(
        f"/api/library/{SHELLY_FILENAME}/companion-ini",
        params={"source": "production", "relative_path": SHELLY_REL_PATH},
    )
    assert resp.status_code == 200
    data = resp.json()
    assert data["success"] is True
    assert data["exists"] is True
    assert data["ini_filename"] == "MET_Shelly_Pro_3EM_Generic.ini"
    assert data["verified"] is True
    assert data["issues"] == []
    assert data["request_count"] == 7
    assert data["variable_count"] == 23
    assert len(data["requests"]) == data["request_count"]
    assert len(data["variables"]) == data["variable_count"]
    assert data["requests"][0]["reqName"] == "Req1"
    assert data["requests"][0]["reqStartRegister"] == "31000"
    assert data["variables"][0]["varName"] == "EM Last Update Timestamp"
    assert "Modbus_RequestsTables={" in data["raw_preview"]
    assert "Modbus_VariablesTables={" in data["raw_preview"]


def test_library_bundle_endpoint_returns_complete_safe_zip() -> None:
    """GET /api/library/{filename}/bundle packages CSV + INI + sources docs + wiring PNG."""
    resp = client.get(
        f"/api/library/{SHELLY_FILENAME}/bundle",
        params={"source": "production", "relative_path": SHELLY_REL_PATH},
    )
    assert resp.status_code == 200
    assert resp.headers["content-type"].startswith("application/zip")
    assert "MET_Shelly_Pro_3EM_Generic_webdyn_bundle.zip" in resp.headers.get(
        "content-disposition", ""
    )

    with zipfile.ZipFile(io.BytesIO(resp.content), "r") as zf:
        assert zf.testzip() is None
        names = set(zf.namelist())
        for member in names:
            assert not member.startswith("/")
            assert ".." not in Path(member).parts

        assert f"WebdynSunPM/{SHELLY_FILENAME}" in names
        assert "WebdynSun/MET_Shelly_Pro_3EM_Generic.ini" in names


def test_companion_ini_detects_omitted_64bit_registers_and_missing_ini(
    tmp_path: Path, monkeypatch
) -> None:
    """Verifies 64-bit omission reporting and graceful handling when no companion .ini exists."""
    prod_root = tmp_path / "production"
    defs_root = tmp_path / "Definitions"
    defs_root.mkdir(parents=True)

    # Case 1: CSV with U64_WB + U16 AND a converted companion .ini
    range_with_ini = prod_root / "VendorA" / "Model64"
    csv_dir = range_with_ini / "WebdynSunPM"
    ini_dir = range_with_ini / "WebdynSun"
    csv_dir.mkdir(parents=True)
    ini_dir.mkdir(parents=True)

    csv_with_ini = csv_dir / "MET_VendorA_Model64.csv"
    csv_with_ini.write_bytes(
        b"modbusRTU;Meter;VendorA;Model64;;;;;;;\r\n"
        b"1;3;100;U16;;Grid Voltage;grid_voltage;0.100000;0.000000;V;4\r\n"
        b"2;3;102;U64_WB;;Total Import Energy 64;total_energy;0.001000;0.000000;kWh;4\r\n"
    )
    ok, _ = convert_sunpm_csv_to_webdynsun_ini(csv_with_ini, ini_dir / "MET_VendorA_Model64.ini")
    assert ok is True

    # Case 2: CSV with U64_WB and NO companion .ini
    range_no_ini = prod_root / "VendorB" / "Solo" / "WebdynSunPM"
    range_no_ini.mkdir(parents=True)
    csv_no_ini = range_no_ini / "INV_VendorB_Solo.csv"
    csv_no_ini.write_bytes(
        b"modbusTCP;Inverter;VendorB;Solo;;;;;;;\r\n"
        b"1;3;40001;U16;;Active Power;active_power;1.000000;0.000000;W;4\r\n"
        b"2;3;40010;F64_WB;;Lifetime Energy;total_energy;1.000000;0.000000;Wh;4\r\n"
    )

    monkeypatch.setattr(web_app, "_library_layout", lambda: ProjectLayout(tmp_path))

    # Verify Case 1: companion .ini exists + 64-bit omission captured
    resp1 = client.get(
        "/api/library/MET_VendorA_Model64.csv/companion-ini",
        params={
            "source": "production",
            "relative_path": "VendorA/Model64/WebdynSunPM/MET_VendorA_Model64.csv",
        },
    )
    assert resp1.status_code == 200
    d1 = resp1.json()
    assert d1["exists"] is True
    assert d1["verified"] is True
    assert d1["variable_count"] == 1
    assert len(d1["omitted_64bit_registers"]) == 1
    assert d1["omitted_64bit_registers"][0]["data_type"] == "U64_WB"
    assert d1["omitted_64bit_registers"][0]["address"] == "102"

    # Verify Case 2: missing .ini returns exists=False gracefully, bundle still succeeds
    resp2 = client.get(
        "/api/library/INV_VendorB_Solo.csv/companion-ini",
        params={
            "source": "production",
            "relative_path": "VendorB/Solo/WebdynSunPM/INV_VendorB_Solo.csv",
        },
    )
    assert resp2.status_code == 200
    d2 = resp2.json()
    assert d2["exists"] is False
    assert d2["verified"] is False
    assert len(d2["omitted_64bit_registers"]) == 1
    assert d2["omitted_64bit_registers"][0]["data_type"] == "F64_WB"

    bundle_resp = client.get(
        "/api/library/INV_VendorB_Solo.csv/bundle",
        params={
            "source": "production",
            "relative_path": "VendorB/Solo/WebdynSunPM/INV_VendorB_Solo.csv",
        },
    )
    assert bundle_resp.status_code == 200
    with zipfile.ZipFile(io.BytesIO(bundle_resp.content), "r") as zf:
        assert zf.namelist() == ["WebdynSunPM/INV_VendorB_Solo.csv"]
