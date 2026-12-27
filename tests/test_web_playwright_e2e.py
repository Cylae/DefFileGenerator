"""End-to-end Playwright Chromium tests against a live local Web Studio FastAPI server."""

from __future__ import annotations

import socket
import threading
import time
import urllib.request
from collections.abc import Iterator
from pathlib import Path

import pytest
import uvicorn

import web.app as web_app


def _wait_for_server(url: str, timeout_s: float = 10.0) -> None:
    deadline = time.monotonic() + timeout_s
    while time.monotonic() < deadline:
        try:
            with urllib.request.urlopen(url, timeout=1.0) as resp:
                if resp.status == 200:
                    return
        except OSError:
            time.sleep(0.05)
    raise RuntimeError(f"Server did not become ready at {url} within {timeout_s}s")


@pytest.fixture(scope="module")
def live_server_url() -> Iterator[str]:
    """Start a real uvicorn server bound to 127.0.0.1:0 for deterministic browser E2E."""
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    sock.bind(("127.0.0.1", 0))
    sock.listen(128)
    port = sock.getsockname()[1]

    config = uvicorn.Config(web_app.app, host="127.0.0.1", port=port, log_level="warning")
    server = uvicorn.Server(config)
    thread = threading.Thread(target=server.run, kwargs={"sockets": [sock]}, daemon=True)
    thread.start()
    base_url = f"http://127.0.0.1:{port}"
    try:
        _wait_for_server(f"{base_url}/api/health")
        yield base_url
    finally:
        server.should_exit = True
        thread.join(timeout=5.0)
        try:
            sock.close()
        except OSError:
            pass


@pytest.fixture(scope="module")
def playwright_browser() -> Iterator[object]:
    """Launch headless Chromium, skipping gracefully only if Playwright/browser is absent."""
    try:
        from playwright.sync_api import sync_playwright
    except ImportError as exc:
        pytest.skip(f"EXTERNALLY_BLOCKED: Playwright package unavailable ({exc})")

    pw = sync_playwright().start()
    try:
        browser = pw.chromium.launch(headless=True)
    except Exception as exc:
        pw.stop()
        pytest.skip(f"EXTERNALLY_BLOCKED: Playwright Chromium browser unavailable offline ({exc})")
    try:
        yield browser
    finally:
        browser.close()
        pw.stop()


def test_web_studio_e2e_workflows(
    live_server_url: str, playwright_browser: object, tmp_path: Path
) -> None:
    """Verify Web Studio v2 flows live in Chromium without page or CSP errors."""
    browser = playwright_browser
    context = browser.new_context(viewport={"width": 1280, "height": 900})  # type: ignore[attr-defined]
    page = context.new_page()
    page_errors: list[str] = []
    page.on("pageerror", lambda err: page_errors.append(str(err)))

    try:
        page.goto(live_server_url, wait_until="networkidle")

        # 1. Accessibility basics & Keyboard Tab Navigation
        assert page.locator(".skip-link").count() == 1
        assert page.locator("html").get_attribute("lang") == "en"
        convert_tab = page.locator("#tabBtnConvert")
        convert_tab.focus()
        page.keyboard.press("ArrowRight")
        assert page.locator("#tabBtnDiscovery").get_attribute("aria-selected") == "true"
        page.keyboard.press("End")
        assert page.locator("#tabBtnLab").get_attribute("aria-selected") == "true"
        page.keyboard.press("Home")
        assert page.locator("#tabBtnConvert").get_attribute("aria-selected") == "true"

        # 2. EN / FR Language Switcher
        page.click("#langToggleBtn")
        assert page.locator("html").get_attribute("lang") == "fr"
        assert "Convertir" in page.locator("#tabBtnConvert").inner_text()
        page.click("#langToggleBtn")
        assert page.locator("html").get_attribute("lang") == "en"

        # 3. Convert + Quality Scorecard + Classic .ini Packing Visualizer
        sample_csv = tmp_path / "e2e_map.csv"
        sample_csv.write_text(
            "Address,Name,Type,Unit,Factor\n"
            "40001,Active Power,U16,W,1\n"
            "40002,Grid Voltage,U16,V,0.1\n"
            "40005,Grid Frequency,U16,Hz,0.01\n",
            encoding="utf-8",
        )
        page.set_input_files("#fileInput", str(sample_csv))
        page.check("#emitIniCheck")
        page.select_option("#sunspecModeSelect", "off")
        page.click("#convertBtn")
        page.wait_for_selector("#resultsSection:not(.hidden)", timeout=15000)
        assert "Grade" in page.locator("#qualityScoreBadge").inner_text()
        assert page.locator("#convertPackingPanel .packing-track").count() >= 1

        # 4. Library Inspector + Inline Spreadsheet Edit + Undo/Redo + .ini Packing Visualizer
        page.click("#tabBtnLibrary")
        page.wait_for_selector("#libraryTableBody tr .inspect-lib-btn", timeout=15000)
        page.locator("#libraryTableBody tr .inspect-lib-btn").first.click()
        page.wait_for_selector("#inspectModal:not(.hidden)", timeout=10000)
        page.wait_for_selector("#inspectScorecardBar .scorecard-strip", timeout=10000)

        page.click("#inspectEditModeBtn")
        page.wait_for_selector("#inspectBulkBar:not(.hidden)", timeout=5000)
        first_addr_input = page.locator('#inspectTableBody tr input[name="address"]').first
        orig_addr = first_addr_input.input_value()

        page.fill("#bulkOffsetInput", "5")
        page.click("#applyBulkOffsetBtn")
        shifted_addr = page.locator(
            '#inspectTableBody tr input[name="address"]'
        ).first.input_value()
        assert shifted_addr != orig_addr

        page.click("#inspectUndoBtn")
        assert (
            page.locator('#inspectTableBody tr input[name="address"]').first.input_value()
            == orig_addr
        )
        page.click("#inspectRedoBtn")
        assert (
            page.locator('#inspectTableBody tr input[name="address"]').first.input_value()
            == shifted_addr
        )

        page.click("#inspectTabIni")
        page.wait_for_selector("#inspectIniPackingVisualizer .packing-track", timeout=10000)
        page.click("#closeInspectModalBtn")
        page.wait_for_selector("#inspectModal", state="hidden", timeout=5000)

        # 5. Side-by-Side Diff Workbench (Versions tab)
        page.click("#tabBtnVersions")
        page.fill(
            "#diffLeftCsvInput",
            "Modbus;Inverter;Lab;M1;;;;;;;\n"
            "1;3;100;U16;;Power;P_AC;1.000000;0.000000;W;4\n"
            "2;3;101;U16;;OldReg;OLD;1.000000;0.000000;V;4\n",
        )
        page.fill(
            "#diffRightCsvInput",
            "Modbus;Inverter;Lab;M1;;;;;;;\n"
            "1;3;100;U16;;Power;P_AC;0.100000;0.000000;kW;4\n"
            "2;3;102;U16;;NewReg;NEW;1.000000;0.000000;A;4\n",
        )
        page.click("#diffCompareBtn")
        page.wait_for_selector("#diffWorkbenchResults:not(.hidden)", timeout=10000)
        summary_text = page.locator("#diffWorkbenchSummary").inner_text()
        assert "+1 added" in summary_text
        assert "~1 modified" in summary_text
        assert "-1 removed" in summary_text

        # 6. Virtual Modbus Lab Tab
        page.click("#tabBtnLab")
        page.fill(
            "#labCsvInput",
            "Modbus;Inverter;Lab;Sim;;;;;;;\n"
            "1;3;40001;U16;;Active Power;P_AC;1.000000;0.000000;W;4\n",
        )
        page.click("#labRunBtn")
        page.wait_for_selector("#labResultsSection:not(.hidden)", timeout=15000)
        assert "Loopback PASS" in page.locator("#labStatusBadge").inner_text()
        assert "127.0.0.1:" in page.locator("#labEndpointBadge").inner_text()
        assert page.locator("#labSampleValuesBody tr").count() >= 1

        assert page_errors == [], f"Uncaught page errors detected: {page_errors}"
    finally:
        context.close()


def test_lab_clears_previous_success_when_classic_conversion_fails(
    live_server_url: str, playwright_browser: object
) -> None:
    context = playwright_browser.new_context()  # type: ignore[attr-defined]
    try:
        page = context.new_page()
        page.goto(live_server_url, wait_until="networkidle")
        page.click("#tabBtnLab")
        text = "Modbus;Meter;Lab;M;;;;;;;\n1;3;10;U64;;Energy;;1;0;Wh;4\n"
        page.fill("#labCsvInput", text)
        page.click("#labRunBtn")
        panel = page.locator("#labResultsSection")
        panel.wait_for(state="visible", timeout=15000)
        assert "Loopback PASS" in page.locator("#labStatusBadge").inner_text()
        assert "INI: 1" in page.locator("#labSignalsBadge").inner_text()

        page.fill("#labCsvInput", text.replace("U64", "F32_B"))
        with page.expect_response("**/api/lab/simulate") as response:
            page.click("#labRunBtn")
        assert response.value.status == 400
        panel.wait_for(state="hidden", timeout=3000)
    finally:
        context.close()
