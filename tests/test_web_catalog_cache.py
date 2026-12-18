"""Targeted regression, invalidation, security, and performance tests for web catalog caching."""

from __future__ import annotations

import os
import threading
import time
from collections.abc import Iterator
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

import web.app as web_app
from web.app import app, clear_library_cache, get_library_cache_stats


def _write_csv(path: Path, data_rows: int) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    header = "modbusRTU;Inverter;Vendor;Model;;;;;;;"
    rows = [f"{i};3;{40000 + i};U16;;Reg{i};reg_{i};1.0;0.0;W;4" for i in range(1, data_rows + 1)]
    path.write_text("\n".join([header, *rows]) + "\n", encoding="utf-8")


@pytest.fixture(autouse=True)
def _reset_cache() -> Iterator[None]:
    clear_library_cache()
    yield
    clear_library_cache()


@pytest.fixture
def client() -> TestClient:
    return TestClient(app)


class TestWebCatalogCaching:
    """Verify mtime-validated caching, invalidation, exclusions, and security gates."""

    def test_library_and_health_cache_reduces_reads_and_latency(
        self, client: TestClient, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        orig_count_regs = web_app._count_csv_registers
        reg_read_calls: list[str] = []

        def tracked_count_regs(filepath: str) -> int:
            reg_read_calls.append(filepath)
            return orig_count_regs(filepath)

        orig_iter_csvs = web_app.iter_definition_csvs
        iter_calls: list[Path] = []

        def tracked_iter_csvs(root: Path, pattern: str = "*.csv") -> list[Path]:
            iter_calls.append(root)
            return orig_iter_csvs(root, pattern)

        monkeypatch.setattr(web_app, "_count_csv_registers", tracked_count_regs)
        monkeypatch.setattr(web_app, "iter_definition_csvs", tracked_iter_csvs)

        t0 = time.perf_counter()
        health_cold = client.get("/api/health")
        t1 = time.perf_counter()
        assert health_cold.status_code == 200
        assert len(iter_calls) == 1

        iter_calls.clear()
        t2 = time.perf_counter()
        health_warm = client.get("/api/health")
        t3 = time.perf_counter()
        assert health_warm.status_code == 200
        assert health_warm.json()["stats"] == health_cold.json()["stats"]
        assert len(iter_calls) == 0
        assert (t3 - t2) < (t1 - t0)

        t4 = time.perf_counter()
        lib_cold = client.get("/api/library")
        t5 = time.perf_counter()
        assert lib_cold.status_code == 200
        cold_items = lib_cold.json()
        assert len(cold_items) >= 600
        assert len(reg_read_calls) == len(cold_items)

        reg_read_calls.clear()
        t6 = time.perf_counter()
        lib_warm = client.get("/api/library")
        t7 = time.perf_counter()
        assert lib_warm.status_code == 200
        assert lib_warm.json() == cold_items
        assert len(reg_read_calls) == 0
        assert (t7 - t6) < (t5 - t4)

        stats = get_library_cache_stats()
        assert stats["catalog_roots"] >= 1
        assert stats["count_roots"] >= 1

    def test_cache_invalidation_on_add_modify_delete(
        self, client: TestClient, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        fake_web_file = tmp_path / "web" / "app.py"
        fake_web_file.parent.mkdir(parents=True, exist_ok=True)
        fake_web_file.write_text("# test anchor\n", encoding="utf-8")
        monkeypatch.setattr(web_app, "__file__", str(fake_web_file))

        prod_dir = tmp_path / "production"
        defs_dir = tmp_path / "Definitions"
        file_a = prod_dir / "VendorA" / "INV_VendorA_M1.csv"
        file_b = prod_dir / "VendorB" / "MET_VendorB_M2.csv"
        file_def = defs_dir / "SEN_VendorD_S1.csv"
        _write_csv(file_a, 2)
        _write_csv(file_b, 3)
        _write_csv(file_def, 1)

        orig_count_regs = web_app._count_csv_registers
        read_paths: list[str] = []

        def spy_count_regs(filepath: str) -> int:
            read_paths.append(os.path.basename(filepath))
            return orig_count_regs(filepath)

        monkeypatch.setattr(web_app, "_count_csv_registers", spy_count_regs)

        # Initial cold load
        res = client.get("/api/library?source=production")
        assert res.status_code == 200
        by_name = {item["filename"]: item for item in res.json()}
        assert set(by_name) == {"INV_VendorA_M1.csv", "MET_VendorB_M2.csv"}
        assert by_name["INV_VendorA_M1.csv"]["registers"] == 2
        assert by_name["MET_VendorB_M2.csv"]["registers"] == 3
        assert sorted(read_paths) == ["INV_VendorA_M1.csv", "MET_VendorB_M2.csv"]

        health = client.get("/api/health").json()
        assert health["stats"]["production_models"] == 2
        assert health["stats"]["definitions_models"] == 1

        # Modify ONLY file_a (guarantee distinct mtime_ns + size)
        read_paths.clear()
        _write_csv(file_a, 5)
        st_a = os.stat(file_a)
        os.utime(file_a, ns=(st_a.st_atime_ns, st_a.st_mtime_ns + 1_000_000))

        res_updated = client.get("/api/library?source=production")
        assert res_updated.status_code == 200
        by_name = {item["filename"]: item for item in res_updated.json()}
        assert by_name["INV_VendorA_M1.csv"]["registers"] == 5
        assert by_name["MET_VendorB_M2.csv"]["registers"] == 3
        assert read_paths == ["INV_VendorA_M1.csv"]

        # Add new nested file_c
        read_paths.clear()
        file_c = prod_dir / "VendorC" / "Range1" / "BAT_VendorC_M3.csv"
        _write_csv(file_c, 4)

        res_added = client.get("/api/library?source=production")
        assert res_added.status_code == 200
        by_name = {item["filename"]: item for item in res_added.json()}
        assert set(by_name) == {"BAT_VendorC_M3.csv", "INV_VendorA_M1.csv", "MET_VendorB_M2.csv"}
        assert by_name["BAT_VendorC_M3.csv"]["registers"] == 4
        assert read_paths == ["BAT_VendorC_M3.csv"]
        assert client.get("/api/health").json()["stats"]["production_models"] == 3

        # Delete file_b
        read_paths.clear()
        file_b.unlink()
        res_deleted = client.get("/api/library?source=production")
        assert res_deleted.status_code == 200
        assert [item["filename"] for item in res_deleted.json()] == [
            "INV_VendorA_M1.csv",
            "BAT_VendorC_M3.csv",
        ]
        assert read_paths == []
        assert client.get("/api/health").json()["stats"]["production_models"] == 2

    def test_sources_subdirectories_excluded_everywhere(
        self, client: TestClient, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        fake_web_file = tmp_path / "web" / "app.py"
        fake_web_file.parent.mkdir(parents=True, exist_ok=True)
        fake_web_file.write_text("# test anchor\n", encoding="utf-8")
        monkeypatch.setattr(web_app, "__file__", str(fake_web_file))

        prod_dir = tmp_path / "production"
        defs_dir = tmp_path / "Definitions"
        _write_csv(prod_dir / "VendorA" / "INV_VendorA_Valid.csv", 2)
        _write_csv(prod_dir / "sources" / "INV_VendorA_RootSource.csv", 2)
        _write_csv(prod_dir / "VendorA" / "sources" / "INV_VendorA_NestedSource.csv", 2)
        _write_csv(defs_dir / "MET_VendorB_Valid.csv", 1)
        _write_csv(defs_dir / "sources" / "MET_VendorB_DefSource.csv", 1)

        health = client.get("/api/health").json()
        assert health["stats"]["production_models"] == 1
        assert health["stats"]["definitions_models"] == 1

        prod_items = client.get("/api/library?source=production").json()
        assert [item["filename"] for item in prod_items] == ["INV_VendorA_Valid.csv"]

        def_items = client.get("/api/library?source=definitions").json()
        assert [item["filename"] for item in def_items] == ["MET_VendorB_Valid.csv"]

        assert client.get("/api/library/INV_VendorA_Valid.csv").status_code == 200
        assert client.get("/api/library/INV_VendorA_Valid.csv/inspect").status_code == 200
        assert client.get("/api/library/INV_VendorA_RootSource.csv").status_code == 404
        assert client.get("/api/library/INV_VendorA_NestedSource.csv/inspect").status_code == 404
        assert client.get("/api/library/MET_VendorB_DefSource.csv").status_code == 404

    def test_monkeypatched_os_path_exists_bypasses_warm_cache(
        self, client: TestClient, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        # Check live catalog warm -> bypass when production disappears
        assert client.get("/api/health").status_code == 200
        assert len(client.get("/api/library").json()) >= 600

        orig_exists = os.path.exists
        monkeypatch.setattr(
            os.path,
            "exists",
            lambda p: False if "production" in str(p) else orig_exists(p),
        )
        assert client.get("/api/library").json() == []
        health_no_prod = client.get("/api/health").json()
        assert health_no_prod["stats"]["production_models"] == 0

        # Restore os.path.exists and verify synthetic fallback when both exist in tmp_path
        monkeypatch.undo()
        fake_web_file = tmp_path / "web" / "app.py"
        fake_web_file.parent.mkdir(parents=True, exist_ok=True)
        fake_web_file.write_text("# test anchor\n", encoding="utf-8")
        monkeypatch.setattr(web_app, "__file__", str(fake_web_file))
        _write_csv(tmp_path / "production" / "VendorP" / "INV_VendorP_M1.csv", 2)
        _write_csv(tmp_path / "Definitions" / "MET_VendorD_M2.csv", 1)

        assert len(client.get("/api/library").json()) == 1
        monkeypatch.setattr(
            os.path,
            "exists",
            lambda p: False if "production" in str(p) else orig_exists(p),
        )
        fallback_items = client.get("/api/library?source=production").json()
        assert [item["filename"] for item in fallback_items] == ["MET_VendorD_M2.csv"]
        assert fallback_items[0]["source"] == "definitions"
        strict = client.get("/api/library?source=production&strict_source=true")
        assert strict.status_code == 200 and strict.json() == []

    @pytest.mark.parametrize(
        "raw_filename",
        [
            "..",
            "%2E",
            "%2E%2E",
            "..%2FMET_Chint_DTSU666.csv",
            "..%5CMET_Chint_DTSU666.csv",
            "subdir%2FMET_Chint_DTSU666.csv",
            "subdir%5CMET_Chint_DTSU666.csv",
            "malicious.exe",
            "wild*.csv",
        ],
    )
    def test_library_rejects_traversal_and_invalid_filenames(
        self, client: TestClient, raw_filename: str
    ) -> None:
        dl_res = client.get(f"/api/library/{raw_filename}")
        assert dl_res.status_code in (400, 404)

        inspect_res = client.get(f"/api/library/{raw_filename}/inspect")
        assert inspect_res.status_code in (400, 404)

    def test_concurrent_library_and_health_access(self, client: TestClient) -> None:
        results: list[tuple[int, int]] = []
        errors: list[Exception] = []
        lock = threading.Lock()

        def worker() -> None:
            try:
                h = client.get("/api/health")
                lib = client.get("/api/library")
                with lock:
                    results.append((h.status_code, len(lib.json())))
            except Exception as exc:  # pragma: no cover - defensive capture
                with lock:
                    errors.append(exc)

        threads = [threading.Thread(target=worker) for _ in range(8)]
        for t in threads:
            t.start()
        for t in threads:
            t.join()

        assert not errors
        assert len(results) == 8
        expected_count = results[0][1]
        assert expected_count >= 600
        assert all(status == 200 and count == expected_count for status, count in results)
