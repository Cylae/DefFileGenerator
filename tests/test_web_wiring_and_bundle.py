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
    assert data["has_range_diagram"] is True
    assert data["range_image_filename"].startswith("Shelly__Pro_3EM__")
    assert data["range_image_url"] == f"/api/wiring/image/range/{data['range_image_filename']}"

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
    assert data["request_count"] == 11
    assert data["variable_count"] == 69
    assert len(data["requests"]) == data["request_count"]
    assert len(data["variables"]) == data["variable_count"]
    assert data["requests"][0]["reqName"] == "Req1"
    assert data["requests"][0]["reqStartRegister"] == "30000"
    assert data["variables"][0]["varName"] == "Device MAC"
    assert "Modbus_RequestsTables={" in data["raw_preview"]
    assert "Modbus_VariablesTables={" in data["raw_preview"]
    assert data["packing_breakdown"] is not None
    assert data["packing_breakdown"]["request_count"] == data["request_count"]
    assert data["packing_breakdown"]["variable_count"] == data["variable_count"]

    abb_resp = client.get(
        "/api/library/MET_ABB_B21_B23_B24_Generic.csv/companion-ini",
        params={
            "source": "production",
            "relative_path": "ABB/B21_B23_B24/WebdynSunPM/MET_ABB_B21_B23_B24_Generic.csv",
        },
    )
    assert abb_resp.status_code == 200
    abb_data = abb_resp.json()
    assert abb_data["packing_breakdown"] is not None
    assert abb_data["packing_breakdown"]["used_words"] == 155
    assert abb_data["packing_breakdown"]["packing_efficiency_pct"] == 100.0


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
        assert zf.namelist() == [
            "WebdynSunPM/INV_VendorB_Solo.csv",
            "wiring/INV_VendorB_Solo_wiring.png",
        ]


def test_supplementary_library_end_to_end() -> None:
    params = {"source": "supplementary"}
    entries = client.get("/api/library", params={**params, "q": "GMX552_GPS"}).json()
    assert len(entries) == 1
    item = entries[0]
    assert item["source"] == "supplementary"
    params["relative_path"] = item["relative_path"]
    url = "/api/library/" + item["filename"]
    csv = client.get(url, params=params)
    assert csv.status_code == 200
    assert client.get(url + "/inspect", params=params).json()["register_count"] == item["registers"]
    ini = client.get(url + "/companion-ini", params=params).json()
    assert ini["verified"] and "GMX500_GPS" in ini["ini_filename"]
    with zipfile.ZipFile(io.BytesIO(client.get(url + "/bundle", params=params).content)) as bundle:
        assert bundle.read("WebdynSunPM/" + item["filename"]) == csv.content
        assert bundle.read("WebdynSun/" + ini["ini_filename"]).startswith(b"Modbus_RequestsTables")
    assert client.get(url, params={**params, "source": "production"}).status_code == 404
    assert client.get("/api/library?source=unknown").status_code == 422
    assert client.get("/api/catalog/verify?source=supplementary").json()["passed"]
    assert client.get("/api/catalog/search?source=supplementary").json()["matched_count"] == 24


def test_supplementary_drift_blocks_downloads(tmp_path: Path, monkeypatch) -> None:
    import shutil

    root = tmp_path / "catalog" / "IMT"
    shutil.copytree(Path(__file__).resolve().parents[1] / "catalog" / "IMT", root)
    monkeypatch.setattr(web_app, "_library_layout", lambda: ProjectLayout(tmp_path))
    csv = next(root.glob("*T_Tm*.csv"))
    params = {"source": "supplementary", "relative_path": "IMT/" + csv.name}
    url = "/api/library/" + csv.name
    assert client.get(url, params=params).status_code == 200
    next(root.glob("*_2T_MB_*.ini")).write_bytes(b"stale")
    for suffix in ("", "/inspect", "/bundle", "/companion-ini", "/wiring"):
        assert client.get(url + suffix, params=params).status_code == 409


@pytest.mark.parametrize(
    "relative",
    [
        "Gill/SEN_Gill_MaxiMet_GMX200_Generic.csv",
        "Gill/SEN_Gill_MaxiMet_GMX552_GPS_Generic.csv",
        "IMT/SEN_IMT_Si_RS485TC_T_Tm_MB_Generic.csv",
    ],
)
def test_wiring_displays_indexed_companion(relative: str, tmp_path: Path, monkeypatch) -> None:
    """A shared Classic map is still a valid companion on the rendered card."""
    from PIL import ImageDraw

    from scripts.generate_wiring_illustrations import render

    labels = []
    draw_text = ImageDraw.ImageDraw.text

    def record_text(draw, xy, text, *args, **kwargs):
        labels.append(text)
        return draw_text(draw, xy, text, *args, **kwargs)

    monkeypatch.setattr(ImageDraw.ImageDraw, "text", record_text)
    root = Path(__file__).resolve().parents[1]
    render(root / "catalog" / relative, tmp_path / "diagram.png", production_root=root)
    assert any(label.endswith("Paired .ini + .csv") for label in labels)


def test_wiring_cache_tracks_library_and_csv_content(tmp_path: Path, monkeypatch) -> None:
    """Two libraries may use the same relative path for different equipment."""
    layout = ProjectLayout(tmp_path)
    monkeypatch.setattr(web_app, "_library_layout", lambda: layout)
    relative = "Acme/Weather/WebdynSunPM/SEN_Acme_Weather.csv"
    url = "/api/library/SEN_Acme_Weather.csv"

    def bundle_png(source: str, root: Path, model: str) -> bytes:
        csv_path = root / relative
        csv_path.parent.mkdir(parents=True, exist_ok=True)
        csv_path.write_bytes(
            f"Modbus;Sensor;Acme;{model};;;;;;;\r\n1;4;100;U16;;Temp;;1;0;C;4\r\n".encode()
        )
        params = {"source": source, "relative_path": relative}
        response = client.get(url + "/bundle", params=params)
        assert response.status_code == 200
        with zipfile.ZipFile(io.BytesIO(response.content)) as bundle:
            png = bundle.read("wiring/SEN_Acme_Weather_wiring.png")
        image_url = client.get(url + "/wiring", params=params).json()["range_image_url"]
        assert client.get(image_url).content == png
        return png

    first = bundle_png("production", layout.production, "One")
    cached = next((tmp_path / "docs/images/ranges").glob("*.png"))
    cached.touch()
    last_write = cached.stat().st_mtime_ns
    assert bundle_png("production", layout.production, "One") == first
    assert cached.stat().st_mtime_ns == last_write
    for broken in (b"partial", first[:-4]):
        cached.write_bytes(broken)
        assert bundle_png("production", layout.production, "One") == first
    ini = layout.production / "Acme/Weather/WebdynSun/SEN_Acme_Weather.ini"
    ini.parent.mkdir()
    assert convert_sunpm_csv_to_webdynsun_ini(layout.production / relative, ini)[0]
    assert bundle_png("production", layout.production, "One") != first
    second = bundle_png("definitions", layout.definitions, "Two")
    assert first != second
    assert len(list((tmp_path / "docs/images/ranges").glob("*.png"))) == 2
    assert bundle_png("production", layout.production, "Three") not in (first, second)


def test_wiring_rejects_oversized_profile(tmp_path: Path, monkeypatch) -> None:
    from DefFileGenerator import wiring_illustrations

    layout = ProjectLayout(tmp_path)
    monkeypatch.setattr(web_app, "_library_layout", lambda: layout)
    monkeypatch.setattr(wiring_illustrations, "_MAX_REGISTERS", 1)
    source = layout.production / SHELLY_REL_PATH
    source.parent.mkdir(parents=True)
    source.write_bytes(
        b"Modbus;Meter;Shelly;Test;;;;;;;\r\n1;3;0;U16;;A;;1;0;;4\r\n2;3;1;U16;;B;;1;0;;4\r\n"
    )
    params = {"source": "production", "relative_path": SHELLY_REL_PATH}
    for suffix in ("wiring", "bundle"):
        response = client.get(f"/api/library/{SHELLY_FILENAME}/{suffix}", params=params)
        assert response.status_code == 409
    assert not list(tmp_path.rglob("*.png"))


def test_wiring_failed_save_preserves_previous_png(tmp_path: Path, monkeypatch) -> None:
    from PIL import Image

    from scripts.generate_wiring_illustrations import render

    def fail_save(_image, output, **kwargs):
        if isinstance(output, Path):
            output.write_bytes(b"partial")
        else:
            output.write(b"partial")
        raise OSError("disk full")

    destination = tmp_path / "cached.png"
    source = Path(__file__).resolve().parents[1] / "production" / SHELLY_REL_PATH
    render(source, destination)
    previous = destination.read_bytes()
    monkeypatch.setattr(Image.Image, "save", fail_save)
    with pytest.raises(OSError, match="disk full"):
        render(source, destination)
    assert destination.read_bytes() == previous
    assert list(tmp_path.iterdir()) == [destination]


def test_wiring_illustrations_are_unique_per_reference_and_render_on_demand(
    tmp_path: Path, monkeypatch
) -> None:
    import hashlib

    from scripts.generate_wiring_illustrations import VENDOR_NOTES, render, safe_name

    assert safe_name(Path("A B/M.csv")) != safe_name(Path("A_B/M.csv"))
    assert safe_name(Path("A__B/M.csv")) != safe_name(Path("A/B/M.csv"))
    assert safe_name(Path("A_/B/M.csv")) != safe_name(Path("A/_B/M.csv"))

    for vendor in ("lovato", "lambrecht", "moxa", "teltonika", "shelly", "eastron"):
        assert vendor in VENDOR_NOTES

    root = Path(__file__).resolve().parents[1] / "production"
    csv_a = (
        root / "Eastron" / "SDM120_Modbus" / "WebdynSunPM" / "MET_Eastron_SDM120_Modbus_Generic.csv"
    )
    csv_b = (
        root / "Eastron" / "SDM230_Modbus" / "WebdynSunPM" / "MET_Eastron_SDM230_Modbus_Generic.csv"
    )
    png_a = tmp_path / "rendered" / safe_name(csv_a.relative_to(root))
    png_b = tmp_path / "rendered" / safe_name(csv_b.relative_to(root))
    assert png_a.name != png_b.name

    render(csv_a, png_a)
    render(csv_b, png_b)
    assert png_a.is_file() and png_b.is_file()
    assert (
        hashlib.sha256(png_a.read_bytes()).hexdigest()
        != hashlib.sha256(png_b.read_bytes()).hexdigest()
    )

    # Empty images_root -> Web Studio renders the range PNG on demand
    empty_images = tmp_path / "empty_images"
    empty_images.mkdir()
    monkeypatch.setattr(web_app, "_wiring_images_root", lambda: empty_images)
    resp = client.get(
        f"/api/library/{SHELLY_FILENAME}/wiring",
        params={"source": "production", "relative_path": SHELLY_REL_PATH},
    )
    assert resp.status_code == 200
    payload = resp.json()
    assert payload["has_range_diagram"] is True
    assert (
        payload["range_image_url"] == f"/api/wiring/image/range/{payload['range_image_filename']}"
    )
    assert (empty_images / "ranges" / payload["range_image_filename"]).is_file()


def test_wiring_vendor_keys_normalized_and_catalog_models_supported(
    tmp_path: Path, monkeypatch
) -> None:
    from PIL import Image

    from scripts.generate_wiring_illustrations import (
        TCP_VENDORS,
        VENDOR_NOTES,
        _detect_transport,
        _normalize_key,
        render,
    )

    for key in TCP_VENDORS:
        assert key == _normalize_key(key), f"Unnormalized TCP_VENDORS key: {key}"
    for key in VENDOR_NOTES:
        assert key == _normalize_key(key), f"Unnormalized VENDOR_NOTES key: {key}"

    assert _detect_transport("StiebelEltron", "ISG_WPM_HeatPump", "OTHER", [], "a.csv") == "TCP"
    assert _detect_transport("go-e", "go_eCharger_API_v2", "OTHER", [], "b.csv") == "TCP"
    assert "eeelektronik" in VENDOR_NOTES
    assert "sofarsolar" in VENDOR_NOTES

    # Supplementary catalog/ equipment (Gill) gets a valid 1200x700 PNG & Web Studio endpoint
    empty_images = tmp_path / "cat_images"
    empty_images.mkdir()
    monkeypatch.setattr(web_app, "_wiring_images_root", lambda: empty_images)
    gill_resp = client.get(
        "/api/library/SEN_Gill_MaxiMet_GMX200_Generic.csv/wiring",
        params={
            "source": "supplementary",
            "relative_path": "Gill/SEN_Gill_MaxiMet_GMX200_Generic.csv",
        },
    )
    assert gill_resp.status_code == 200
    gill_data = gill_resp.json()
    assert gill_data["has_range_diagram"] is True
    assert gill_data["range_image_filename"].startswith("catalog__Gill__")
    out_png = empty_images / "ranges" / gill_data["range_image_filename"]
    assert out_png.is_file()
    with Image.open(out_png) as img:
        assert img.size == (1200, 700)

    # RS-485 & Sensor profiles also render cleanly at 1200x700
    prod_root = Path(__file__).resolve().parents[1] / "production"
    for rel in (
        "ABB/ACS580_Drive/WebdynSunPM/OTH_ABB_ACS580_Drive_Generic.csv",
        "KippZonen/SMP10/WebdynSunPM/SEN_KippZonen_SMP10_Generic.csv",
    ):
        target = tmp_path / Path(rel).with_suffix(".png").name
        render(prod_root / rel, target, production_root=prod_root)
        with Image.open(target) as img:
            assert img.size == (1200, 700)
