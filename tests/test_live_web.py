"""Network-level Studio checks with a temporary catalog and an ephemeral browser profile."""

import os
import shutil
import socket
import subprocess
import tempfile
import threading
import time
from collections.abc import Iterator
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import httpx
import pytest
import uvicorn

import web.app as studio
from DefFileGenerator.project_layout import ProjectLayout

DEFINITION = b"Modbus;Inverter;Lab;PV;;;;;;;\r\n1;3;0;U16;;Voltage;U_AC;0.100000;0.000000;V;4\r\n"
FILENAME = "INV_Lab_PV.csv"
MANUAL = b"Address,Name,Type,Factor,Unit\n0,Voltage,U16,0.1,V\n"


@pytest.fixture(scope="module")
def live(tmp_path_factory: pytest.TempPathFactory) -> Iterator[httpx.Client]:
    root = tmp_path_factory.mktemp("studio")
    layout = ProjectLayout(root)
    sample = layout.production_definition("Lab", "PV", FILENAME)
    sample.parent.mkdir(parents=True)
    sample.write_bytes(DEFINITION)
    sample.with_name("INV_Lab_Broken.csv").write_bytes(b"bad header\n")
    with pytest.MonkeyPatch.context() as patch, socket.socket() as sock:
        patch.setattr(studio, "_library_layout", lambda: layout)
        patch.setattr(studio, "_WORKSPACE_ROOT", root)
        patch.setattr(tempfile, "tempdir", str(root))
        sock.bind(("127.0.0.1", 0))
        url = f"http://127.0.0.1:{sock.getsockname()[1]}"
        server = uvicorn.Server(
            uvicorn.Config(
                studio.app, log_config=None, access_log=False, timeout_graceful_shutdown=5
            )
        )
        worker = threading.Thread(target=server.run, kwargs={"sockets": [sock]}, daemon=True)
        worker.start()
        try:
            deadline = time.monotonic() + 30
            while not server.started and worker.is_alive() and time.monotonic() < deadline:
                time.sleep(0.01)
            assert server.started, "Uvicorn failed to start on its bound loopback socket"
            with httpx.Client(base_url=url, timeout=30, trust_env=False) as client:
                assert client.get("/api/health").json()["stats"]["production_models"] == 2
                yield client
        finally:
            server.should_exit = True
            worker.join(timeout=10)
            studio.clear_library_cache()
            assert not worker.is_alive(), "Uvicorn failed to shut down"


def test_conversion_preview_validation_and_concurrent_isolation(live: httpx.Client) -> None:
    def convert(model: str) -> bytes:
        response = live.post(
            "/api/convert",
            data={"manufacturer": "Lab", "model": model, "sunspec_mode": "off"},
            files={"file": ("map.csv", MANUAL)},
        )
        assert response.status_code == 200, response.text
        result = response.json()
        assert result["success"] and result["is_valid"]
        assert result["extracted_count"] == result["register_count"] == len(result["preview"]) == 1
        assert result["filename"] == f"lab_{model.lower()}_definition.csv"
        assert str(result["preview"][0]["Address"]) == "0"
        assert result["preview"][0]["Factor"] == "0.100000"
        content = result["csv_content"].encode()
        assert content.startswith(f"Modbus;Inverter;Lab;{model};".encode())
        assert all(len(line.split(b";")) == 11 for line in content.splitlines())
        return content

    with ThreadPoolExecutor(max_workers=4) as pool:
        definitions = list(pool.map(convert, ["PV", "PV2", "PV3", "PV"], timeout=60))
    assert definitions[0] == definitions[-1]
    validation = live.post("/api/validate", files={"file": (FILENAME, definitions[0])})
    assert validation.status_code == 200 and validation.json()["valid"]
    assert definitions[0].count(b"\r\n") == definitions[0].count(b"\n") == 2


def test_catalog_inspection_download_and_invalid_selection(live: httpx.Client) -> None:
    url = f"/api/library/{FILENAME}"
    download = live.get(url)
    assert download.content == DEFINITION
    assert download.headers["content-disposition"] == f'attachment; filename="{FILENAME}"'
    assert download.headers["content-type"].startswith("text/csv")
    for path in (f"../{FILENAME}", f"Lab/../{FILENAME}", f"..\\{FILENAME}", "other.csv"):
        assert (
            live.get(url, params={"source": "production", "relative_path": path}).status_code == 400
        )
    inspected = live.get(url + "/inspect").json()
    assert inspected["pillars_valid"] and inspected["csv_content"].encode() == download.content
    entries = live.get("/api/library").json()
    assert {item["filename"]: item["pillars_valid"] for item in entries} == {
        FILENAME: True,
        "INV_Lab_Broken.csv": False,
    }


def test_validation_errors_and_upload_size_limit(live: httpx.Client) -> None:
    oversized = b"x" * (studio.MAX_UPLOAD_BYTES + 1)
    response = live.post("/api/convert", files={"file": ("oversized.csv", oversized)})
    assert response.status_code == 413
    assert "limit" in response.json()["detail"]
    invalid = live.post("/api/convert", files={"file": ("bad.csv", b"No register table")})
    assert invalid.status_code == 400 and invalid.json()["detail"]
    broken = live.post(
        "/api/validate", files={"file": (FILENAME, DEFINITION.replace(b";0;U16", b";65536;U16"))}
    )
    assert broken.status_code == 200
    assert not broken.json()["valid"]
    assert any(issue["severity"] == "ERROR" for issue in broken.json()["issues"])


def test_headers_on_html_assets_and_api_errors(live: httpx.Client) -> None:
    for path, code in (("/", 200), ("/static/app.js", 200), ("/api/library/bad", 400)):
        response = live.get(path)
        assert response.status_code == code
        assert response.headers["x-content-type-options"] == "nosniff"
        assert response.headers["referrer-policy"] == "no-referrer"
        assert "frame-ancestors 'none'" in response.headers["content-security-policy"]


def _browser() -> Path | None:
    for binary in ("google-chrome", "chromium", "chromium-browser", "msedge"):
        found = shutil.which(binary)
        if found:
            return Path(found)
    for root in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
        if root in os.environ:
            for exe in (
                "Google/Chrome/Application/chrome.exe",
                "Microsoft/Edge/Application/msedge.exe",
            ):
                path = Path(os.environ[root]) / exe
                if path.is_file():
                    return path
    app = Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
    return app if app.is_file() else None


def test_studio_assets_and_headless_browser(live: httpx.Client, tmp_path: Path) -> None:
    assert 'id="convertBtn"' in live.get("/").text
    assert "triggerDownload" in live.get("/static/app.js").text
    assert live.get("/static/styles.css").status_code == 200
    browser = _browser()
    if browser is None:
        print("Headless browser unavailable. Static asset checks executed.")
        return
    profile = tmp_path / "profile"
    with subprocess.Popen(
        [
            str(browser),
            "--headless=new",
            "--remote-debugging-address=127.0.0.1",
            "--remote-debugging-port=0",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-background-networking",
            "--disable-sync",
            "--no-proxy-server",
            "--host-resolver-rules=MAP * ~NOTFOUND, EXCLUDE 127.0.0.1",
            f"--user-data-dir={profile}",
            str(live.base_url),
        ],
        cwd=tmp_path,
    ) as process:
        try:
            port_file = profile / "DevToolsActivePort"
            deadline = time.monotonic() + 45
            while time.monotonic() < deadline and process.poll() is None:
                if (
                    port_file.is_file()
                    and len(port_file.read_text(encoding="utf-8").splitlines()) >= 2
                ):
                    break
                time.sleep(0.05)
            else:
                pytest.fail(
                    f"{browser.name} did not launch in 45 seconds. Exit code {process.poll()}"
                )
            port = int(port_file.read_text(encoding="utf-8").splitlines()[0])
            subprocess.run(
                [
                    "node",
                    str(Path(__file__).with_name("live_web_browser.mjs")),
                    str(port),
                    str(live.base_url),
                ],
                cwd=tmp_path,
                check=True,
                timeout=90,
            )
            assert process.wait(timeout=20) == 0
        finally:
            if process.poll() is None:
                process.kill()
                process.wait(timeout=5)
    download = (tmp_path / "lab_pv_definition.csv").read_bytes()
    assert download.startswith(b"Modbus;Inverter;Lab;PV;")
    assert download.count(b"\r\n") == download.count(b"\n") == 2
