"""
Test suite for Web UI assets and FastAPI endpoints for Versions & Commits
and Duplicates & Quality Dashboard.
"""

import asyncio
import io
import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import patch

import httpx
import pytest
from fastapi import UploadFile
from fastapi.testclient import TestClient

import web.app as web_app_module
from DefFileGenerator.version_manager import DefinitionVersionControl
from web.app import app


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("factor", "NaN"),
        ("factor", "-Infinity"),
        ("offset", "1e9999"),
        ("factor", True),
        ("offset", False),
        ("address", True),
    ],
)
def test_revalidation_rejects_nonfinite_or_boolean_numbers(field, value):
    row = {"name": "Power", "address": 0, field: value}
    payload = {"filename": "INV_Lab_PV.csv", "registers": [row]}
    with TestClient(app) as client:
        result = client.post("/api/definition/revalidate", json=payload)
        assert result.status_code in (400, 422)
        assert "csv_content" not in result.json()


@pytest.mark.parametrize(
    "filename", ["NUL.csv", "COM1.csv", "LPT¹.csv", "é" * 130 + ".csv", "x:stream.csv"]
)
def test_invalid_cross_platform_upload_name(filename):
    with TestClient(app) as client:
        result = client.post(
            "/api/convert", files={"file": (filename, b"Address,Name,Type\n1,Current,U16\n")}
        )
        assert result.status_code == 400
        assert "Invalid filename" in result.json()["detail"]


@pytest.mark.parametrize("ext", [".tsv", ".txt"])
def test_conversion_of_tab_delimited_maps(ext):
    with TestClient(app) as client:
        result = client.post(
            "/api/convert", files={"file": ("map" + ext, b"Address\tName\tType\n0\tPower\tU16\n")}
        )
        assert result.status_code == 200
        assert ";3;0;U16;" in result.json()["csv_content"]


@pytest.mark.parametrize(
    ("name", "value"),
    [
        ("sunspec_base", -1),
        ("sunspec_base", 65536),
        ("sunspec_ports", -1),
        ("sunspec_ports", 65),
        ("address_offset", 65536),
        ("sunspec_mode", "typo"),
    ],
)
def test_conversion_rejects_invalid_options_before_parsing(name, value):
    with TestClient(app) as client, patch.object(web_app_module, "_convert_document") as convert:
        result = client.post(
            "/api/convert",
            files={"file": ("map.csv", b"Address,Name,Type\n0,Power,U16\n")},
            data={name: value},
        )
        convert.assert_not_called()
        assert result.status_code in (400, 422)


@pytest.mark.parametrize(
    "bad_fields",
    [
        {"base_address": True},
        {"mppt_ports": False},
        {"model_ids": [True, 701]},
        {"model_ids": [1, 701, 701]},
    ],
)
def test_sunspec_rejects_invalid_numeric_options(bad_fields):
    with TestClient(app) as client:
        result = client.post("/api/sunspec/generate", json=bad_fields)
        assert result.status_code in (400, 422)


def test_upload_disk_io_off_event_loop(tmp_path):
    class TrackedFile(io.BytesIO):
        def write(self, data: bytes) -> int:
            assert threading.get_ident() != caller
            return super().write(data)

    caller = threading.get_ident()
    upload = UploadFile(file=io.BytesIO(b"abc"), filename="map.csv")
    destination = tmp_path / "source.csv"
    with patch("builtins.open", return_value=TrackedFile()) as mocked:
        asyncio.run(web_app_module._save_upload(upload, str(destination)))
        mocked.assert_called_once()
    assert upload.file.closed


def test_json_requests_are_size_limited_with_or_without_length():
    async def send():
        async def chunks():
            yield b'{"query":"'
            yield b' "}'

        async with httpx.AsyncClient(
            transport=httpx.ASGITransport(app=app), base_url="http://test"
        ) as client:
            for content in (chunks(), b'{"query":" "}'):
                result = await client.post(
                    "/api/discovery/lookup",
                    content=content,
                    headers={"content-type": "application/json"},
                )
                assert result.status_code == 413

    with patch.object(web_app_module, "MAX_UPLOAD_BYTES", 10):
        asyncio.run(send())


def test_cross_origin_browser_mutations_rejected_before_version_store_access():
    with TestClient(app) as client, patch.object(web_app_module, "_get_version_control") as store:
        for endpoint in ("restore", "commit"):
            result = client.post(
                f"/api/versions/{endpoint}", headers={"Origin": "https://example.invalid"}, json={}
            )
            assert result.status_code == 403
        store.assert_not_called()


class TestWebApiAndStaticAssets(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        tmp_root = Path(self._tmp.name)
        src_dir = tmp_root / "defs"
        src_dir.mkdir()
        sample_csv = src_dir / "INV_Demo_Model1.csv"
        sample_csv.write_bytes(
            b"Modbus;Inverter;Demo;Model1;;;;;;;\r\n"
            b"1;3;100;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n"
        )
        self._vc = DefinitionVersionControl(repo_root=tmp_root, store_dir=tmp_root / "history")
        self._vc.commit(src_dir, message="Initial demo snapshot", author="Test")
        sample_csv.write_bytes(
            b"Modbus;Inverter;Demo;Model1;;;;;;;\r\n"
            b"1;3;100;U16;;Active Power;P_AC;0.100000;0.000000;kW;4\r\n"
        )
        self._vc.commit(src_dir, message="Update Active Power scale", author="Test")
        self._vc_patcher = patch.object(
            web_app_module, "_get_version_control", return_value=self._vc
        )
        self._vc_patcher.start()
        self.client = TestClient(app)

    def tearDown(self) -> None:
        self._vc_patcher.stop()
        self._tmp.cleanup()

    def test_root_index_contains_new_tabs(self) -> None:
        """Verifies that index.html contains the new tabs, panes, and modal."""
        response = self.client.get("/")
        self.assertEqual(response.status_code, 200)
        content = response.text

        # Navigation tabs
        self.assertIn('id="tabBtnVersions"', content)
        self.assertIn('data-tab="tab-versions"', content)
        self.assertIn("Versions & Commits", content)

        self.assertIn('id="tabBtnDuplicates"', content)
        self.assertIn('data-tab="tab-duplicates"', content)
        self.assertIn("Duplicates & Quality", content)

        # Tab Panes
        self.assertIn('id="tab-versions"', content)
        self.assertIn('id="tab-duplicates"', content)

        # Restore modal
        self.assertIn('id="restoreModal"', content)
        self.assertIn('id="confirmRestoreBtn"', content)
        self.assertIn('id="restoreTargetDir"', content)
        self.assertIn('id="restorePreviewList"', content)

        # 5 Pillars cards
        self.assertIn("1. UTF-8 without BOM", content)
        self.assertIn("2. CRLF Line Endings", content)
        self.assertIn("3. Strict 11 Columns", content)
        self.assertIn("4. Sequential Index", content)
        self.assertIn("5. Qualified Types & Tags", content)

        # Duplicate section tables
        self.assertIn('id="categoryConflictTable"', content)
        self.assertIn('id="aliasTable"', content)
        self.assertIn('id="hardwareFamilyTable"', content)

    def test_static_app_js_contains_handlers(self) -> None:
        """Verifies that /static/app.js serves the logic for both new tabs."""
        response = self.client.get("/static/app.js")
        self.assertEqual(response.status_code, 200)
        js = response.text

        # Tab bindings
        self.assertIn("tabBtnVersions", js)
        self.assertIn("tabBtnDuplicates", js)

        # Versions logic
        self.assertIn("loadVersions", js)
        self.assertIn("inspectCommit", js)
        self.assertIn("renderCommitDiff", js)
        self.assertIn("renderCommitManifest", js)
        self.assertIn("openRestoreModal", js)

        # Duplicates logic
        self.assertIn("loadDuplicates", js)
        self.assertIn("renderDuplicates", js)
        self.assertIn("renderCategoryConflicts", js)
        self.assertIn("renderAliasClusters", js)
        self.assertIn("renderHardwareFamilies", js)

    def test_api_versions_log(self) -> None:
        """Verifies GET /api/versions returns commit list."""
        response = self.client.get("/api/versions?limit=10")
        self.assertEqual(response.status_code, 200)
        commits = response.json()
        self.assertIsInstance(commits, list)
        if commits:
            commit = commits[0]
            self.assertIn("commit_id", commit)
            self.assertIn("author", commit)
            self.assertIn("timestamp", commit)
            self.assertIn("message", commit)
            self.assertIn("files_count", commit)
            self.assertTrue("total_registers" in commit or "changes" in commit)

    def test_api_versions_commit_details(self) -> None:
        """Verifies GET /api/versions/{commit_id} returns metadata and manifest."""
        history = self.client.get("/api/versions?limit=1").json()
        if not history:
            self.skipTest("No commits in history to test details")

        commit_id = history[0]["commit_id"]
        response = self.client.get(f"/api/versions/{commit_id}")
        self.assertEqual(response.status_code, 200)
        data = response.json()
        self.assertEqual(data["commit_id"], commit_id)
        self.assertIn("manifest", data)
        self.assertIsInstance(data["manifest"], dict)

    def test_api_versions_diff(self) -> None:
        """Verifies GET /api/versions/{commit_id}/diff returns semantic diff."""
        history = self.client.get("/api/versions?limit=1").json()
        if not history:
            self.skipTest("No commits in history to test diff")

        commit_id = history[0]["commit_id"]
        response = self.client.get(f"/api/versions/{commit_id}/diff")
        self.assertEqual(response.status_code, 200)
        data = response.json()
        self.assertIn("commit_a", data)
        self.assertIn("added_files", data)
        self.assertIn("modified_files", data)
        self.assertIn("removed_files", data)
        self.assertIn("file_diffs", data)

    def test_api_versions_not_found(self) -> None:
        """Verifies 404 on invalid commit_id."""
        response = self.client.get("/api/versions/0000000000000000")
        self.assertEqual(response.status_code, 404)

    def test_api_versions_restore_to_temp_dir(self) -> None:
        """Verifies restoring definitions within workspace root and rejecting arbitrary OS temp."""
        history = self.client.get("/api/versions?limit=1").json()
        if not history:
            self.skipTest("No commits in history to test restore")

        commit_id = history[0]["commit_id"]
        with tempfile.TemporaryDirectory() as tmp_dir:
            # Arbitrary OS temp outside workspace must be rejected
            rejected = self.client.post(
                "/api/versions/restore",
                json={"commit_id": commit_id, "target_dir": str(tmp_dir), "file_name": None},
            )
            self.assertEqual(rejected.status_code, 403)

            # Subdirectory inside workspace root succeeds
            restore_dir = Path(tmp_dir) / "restore_out"
            with patch("web.versions_discovery._WORKSPACE_ROOT", Path(tmp_dir)):
                payload = {
                    "commit_id": commit_id,
                    "target_dir": "restore_out",
                    "file_name": None,
                }
                response = self.client.post("/api/versions/restore", json=payload)
            self.assertEqual(response.status_code, 200)
            data = response.json()
            self.assertTrue(data["success"])
            self.assertEqual(data["commit_id"], commit_id)
            self.assertGreater(data["restored_count"], 0)
            self.assertTrue(restore_dir.is_dir())

    def test_api_duplicates_report(self) -> None:
        """Verifies GET /api/duplicates returns complete report with clusters."""
        response = self.client.get("/api/duplicates?path=production")
        self.assertEqual(response.status_code, 200)
        data = response.json()
        self.assertIn("target_directory", data)
        self.assertIn("total_files_scanned", data)
        self.assertIn("total_duplicate_files", data)
        self.assertIn("category_conflict_clusters", data)
        self.assertIn("alias_clusters", data)
        self.assertIn("exact_body_clusters", data)
        self.assertGreater(data["total_files_scanned"], 0)


if __name__ == "__main__":
    unittest.main()


def test_edit_coefficient_retains_small_measurements():
    import pytest
    from fastapi import HTTPException

    from web.app import _edit_coefficient

    assert float(_edit_coefficient("1e-8", "Factor", 1)) == 1e-8
    with pytest.raises(HTTPException):
        _edit_coefficient("1e-9999", "Factor", 1)


def test_library_path_containment_rejects_escape_paths(tmp_path: Path) -> None:
    """Verify all library helper entrypoints reject paths outside allowed catalog roots."""
    import pytest
    from fastapi import HTTPException

    from web.app import (
        _build_companion_ini_response,
        _build_paired_bundle_bytes,
        _build_wiring_range_response,
        _ensure_library_path_contained,
    )

    outside_csv = tmp_path / "escape.csv"
    outside_csv.write_text(
        "Modbus;Inverter;Test;Escape;;;;;;;\r\n1;3;100;U16;;P;P_AC;1.000000;0.000000;W;4\r\n",
        encoding="utf-8",
    )

    for helper in (
        _ensure_library_path_contained,
        _build_wiring_range_response,
        _build_companion_ini_response,
        _build_paired_bundle_bytes,
    ):
        with pytest.raises(HTTPException) as exc_info:
            helper(outside_csv)
        assert exc_info.value.status_code == 400


@pytest.mark.parametrize(
    "fields",
    [
        {"profile": "unrecognized"},
        {"profile": "typo700"},
        {"topology": "other"},
        {"category": "MeteringTypo"},
        {"model_ids": [1, 99999, 701]},
        {"model_ids": [701, 1]},
        {"model_ids": [1, 103], "profile": "DER700"},
        {"model_ids": [1, 701], "profile": "Legacy"},
        {"model_ids": [1, 101, 103], "profile": "Legacy"},
    ],
)
def test_sunspec_no_silent_substitution(fields):
    with TestClient(app) as client:
        response = client.post("/api/sunspec/generate", json=fields)
    assert response.status_code == 400
    assert "csv_content" not in response.json()


def test_sunspec_explicit_zero_and_invalid_mode():
    with TestClient(app) as client:
        response = client.post("/api/sunspec/evaluate", data={"mode": "force", "base_address": 0})
        assert response.status_code == 200
        assert response.json()["targets"][0]["base_address"] == 0
        assert client.post("/api/sunspec/evaluate", data={"mode": "typo"}).status_code == 400
        response = client.post(
            "/api/sunspec/generate",
            json={
                "profile": "Legacy",
                "topology": "1phase",
                "base_address": 0,
            },
        )
        assert response.status_code == 200
        content = response.json()["csv_content"]
        assert ";2;U16;;SunSpec Model 1 ID;" in content
        assert "SunSpec Model 101 ID" in content
        assert "SunSpec Model 103 ID" not in content


@pytest.mark.parametrize("endpoint", ["convert", "definition/revalidate"])
def test_failed_tagging_cannot_return_success(endpoint):
    with (
        TestClient(app) as client,
        patch(
            "DefFileGenerator.knowledge_miner.enrich_definition_file",
            side_effect=OSError("private path"),
        ),
    ):
        if endpoint == "convert":
            res = client.post(
                "/api/convert", files={"file": ("map.csv", b"Address,Name,Type\n0,Power,U16\n")}
            )
        else:
            res = client.post(
                "/api/definition/revalidate",
                json={
                    "filename": "INV_Lab_Test.csv",
                    "registers": [{"name": "Power", "address": 0}],
                },
            )
    assert res.status_code == 400
    assert "private path" not in res.text
    assert "csv_content" not in res.json()


@pytest.mark.parametrize("failure", ["invalid", "exception"])
@pytest.mark.parametrize("endpoint", ["convert", "sunspec/generate"])
def test_failed_sunspec_cannot_return_success(failure, endpoint, tmp_path):
    with (
        TestClient(app) as client,
        patch("DefFileGenerator.sunspec.SunSpecDefinitionGenerator.generate") as generate,
    ):
        if failure == "invalid":
            generate.return_value.is_valid = False
            generate.return_value.output_path = tmp_path / "invalid.csv"
            generate.return_value.output_path.write_text("invalid", encoding="utf-8")
        else:
            generate.side_effect = OSError("private path")
        if endpoint == "convert":
            res = client.post(
                "/api/convert",
                files={"file": ("map.csv", b"Address,Name,Type\n0,Power,U16\n")},
                data={"sunspec_mode": "force"},
            )
        else:
            res = client.post("/api/sunspec/generate", json={})
    assert generate.called
    assert res.status_code == 400
    assert "private path" not in res.text
    assert "csv_content" not in res.json()


def test_security_hardening_version_filename_duplicates_and_discovery_origin() -> None:
    """Reject traversal filenames (400), raw OS temp duplicate walks (403), and cross-site discovery POSTs."""
    import tempfile

    with TestClient(app) as client:
        hist = client.get("/api/versions", params={"file_name": "../secret.csv"})
        assert hist.status_code == 400

        diff = client.get("/api/versions/abc123/diff", params={"file_name": "../secret.csv"})
        assert diff.status_code == 400

        dup_temp = client.get("/api/duplicates", params={"path": tempfile.gettempdir()})
        assert dup_temp.status_code == 403

        unc_slash = client.get("/api/duplicates", params={"path": "//127.0.0.1/c$/Windows"})
        assert unc_slash.status_code == 400

        bad_commit = client.post(
            "/api/versions/commit",
            json={"path": "nonexistent_dir_xyz", "message": "test"},
        )
        assert bad_commit.status_code in (400, 404)
        assert str(web_app_module._WORKSPACE_ROOT) not in bad_commit.text

        cross_origin = client.post(
            "/api/discovery/lookup",
            json={"query": "Huawei SUN2000"},
            headers={"Origin": "https://evil.example"},
        )
        assert cross_origin.status_code == 403


def test_editor_preserves_forced_write_header(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(web_app_module, "__file__", str(tmp_path / "web/app.py"))
    definition = tmp_path / "production/MET_Lab_Test.csv"
    definition.parent.mkdir()
    content = b"Modbus;Meter;Lab;Test;3;;;;;;\r\n1;3;0;U16;;Signal;;1.000000;0.000000;V;4\r\n"
    definition.write_bytes(content)
    with TestClient(app) as client:
        inspected = client.get("/api/library/MET_Lab_Test.csv/inspect").json()
        assert inspected["header"]["forced_write"] == "3"
        payload = dict(
            inspected["header"],
            filename=definition.name,
            registers=inspected["registers"],
            auto_tag=False,
        )
        response = client.post("/api/definition/revalidate", json=payload)
        assert response.status_code == 200
        assert response.json()["csv_content"].encode() == content
    assert definition.read_bytes() == content


def test_web_confine_path_dot_dirs_catalog_dir_redaction_and_sunspec_ext(tmp_path):
    from fastapi import HTTPException

    from web.app import _library_layout, _relative_catalog_label
    from web.versions_discovery import _confine_path

    # _confine_path rejects dot-directories like .git / .env / .agent
    for dot_target in (".git/config", ".env", ".agent/skills/foo"):
        with pytest.raises(HTTPException) as exc_info:
            _confine_path(dot_target)
        assert exc_info.value.status_code == 403

    # _relative_catalog_label never leaks absolute filesystem paths
    label = _relative_catalog_label(tmp_path / "outside" / "catalog", _library_layout())
    assert not label.startswith(("/", "\\"))
    assert ":" not in label

    # /api/sunspec/evaluate enforces extension allowlist
    with TestClient(app) as client:
        resp = client.post(
            "/api/sunspec/evaluate",
            files={"file": ("payload.exe", b"MZ\x90\x00", "application/octet-stream")},
            data={"mode": "auto"},
        )
        assert resp.status_code == 400
        assert "Unsupported file extension" in resp.json()["detail"]
