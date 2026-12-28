"""Warnings must survive every catalog projection even when syntax is valid."""

from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from DefFileGenerator.catalog_service import search_catalog
from DefFileGenerator.main import main
from DefFileGenerator.project_layout import ProjectLayout
from web import app as web_app

PROFILE = "COM_Sungrow_TI_20251013_Generic.csv"


def test_legacy_warning_survives_search_and_library(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    prod = tmp_path / "production"
    folder = prod / "Sungrow/TI_20251013/WebdynSunPM"
    folder.mkdir(parents=True)
    for filename in (PROFILE, "COM_Sungrow_LC300_Master_V8_Generic.csv"):
        (folder / filename).write_bytes(
            b"Modbus;Logger;Sungrow;LC300;;;;;;;\r\n"
            b"1;4;33303;U16;;System available charge energy;;0;0;kWh;4\r\n"
        )
    entries = {item.filename: item.to_dict() for item in search_catalog(prod).entries}
    warning = entries[PROFILE]["deployment_warning"]
    assert "IEC 104" in warning and "DO NOT DEPLOY" in warning
    assert not entries["COM_Sungrow_LC300_Master_V8_Generic.csv"]["deployment_warning"]
    main(["catalog", "search", "--path", str(prod)])
    assert capsys.readouterr().out.count(warning) == 1
    monkeypatch.setattr(web_app, "_library_layout", lambda: ProjectLayout(root=tmp_path))
    client = TestClient(web_app.app)
    for url in ("/api/catalog/search", "/api/library"):
        result = client.get(url)
        assert result.status_code == 200
        items = result.json()
        if isinstance(items, dict):
            items = items["entries"]
        assert [i["filename"] for i in items if i["deployment_warning"] == warning] == [PROFILE]
