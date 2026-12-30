#!/usr/bin/env python3
"""Unified verification runner for DefFileGenerator (worktree & sandbox safe).

Runs quality, security, frontend contract, production 5-pillar, packaging,
and pytest gates using temporary cache directories so it works reliably
both locally and inside restricted/read-only sandboxes.

Usage:
    python .agent/skills/verification-and-e2e/scripts/verify_all.py --quick
    python .agent/skills/verification-and-e2e/scripts/verify_all.py --full
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from dataclasses import asdict, dataclass
from pathlib import Path

from defusedxml.ElementTree import parse

REPO_ROOT = Path(__file__).resolve().parents[4]

FAST_TEST_FILES = [
    "tests/test_version_consistency.py",
    "tests/test_build_exe.py",
    "tests/test_definitions_library.py",
    "tests/test_webdynsun_ini.py",
    "tests/test_5pillars_strict_certification.py",
]

REQUIRED_WHEEL_FILES = {
    "generate_webdyn_def.py",
    "doc_to_webdyn.py",
    "DefFileGenerator/catalog_service.py",
    "DefFileGenerator/cli/commands_lab.py",
    "DefFileGenerator/core/__init__.py",
    "DefFileGenerator/core/backends/__init__.py",
    "DefFileGenerator/core/backends/base.py",
    "DefFileGenerator/core/backends/commissioning_bundle.py",
    "DefFileGenerator/core/backends/home_assistant.py",
    "DefFileGenerator/core/backends/ir_json.py",
    "DefFileGenerator/core/backends/mbpoll.py",
    "DefFileGenerator/core/backends/sunspec_json.py",
    "DefFileGenerator/core/backends/telegraf.py",
    "DefFileGenerator/core/backends/webdyn_classic.py",
    "DefFileGenerator/core/backends/webdyn_sunpm.py",
    "DefFileGenerator/core/compiler.py",
    "DefFileGenerator/core/ir.py",
    "DefFileGenerator/core/ir_adapters.py",
    "DefFileGenerator/core/ir_ingest.py",
    "DefFileGenerator/core/ir_models.py",
    "DefFileGenerator/core/ir_parse.py",
    "DefFileGenerator/core/ir_schema.py",
    "DefFileGenerator/core/ir_types.py",
    "DefFileGenerator/core/ir_webdyn.py",
    "DefFileGenerator/core/ir_schema_v3.json",
    "DefFileGenerator/core/protocol_intel.py",
    "DefFileGenerator/error_codes.py",
    "DefFileGenerator/gui_parts/__init__.py",
    "DefFileGenerator/gui_parts/catalog_browser_tab.py",
    "DefFileGenerator/gui_parts/convert_preview.py",
    "DefFileGenerator/gui_parts/convert_tab.py",
    "DefFileGenerator/gui_parts/convert_ui.py",
    "DefFileGenerator/gui_parts/convert_worker.py",
    "DefFileGenerator/gui_parts/metadata.py",
    "DefFileGenerator/gui_parts/scorecard_panel.py",
    "DefFileGenerator/gui_parts/templates_logs_tabs.py",
    "DefFileGenerator/gui_parts/validator_tab.py",
    "DefFileGenerator/gui_parts/wiring_preview_dialog.py",
    "DefFileGenerator/extractors/__init__.py",
    "DefFileGenerator/extractors/columns.py",
    "DefFileGenerator/extractors/docx.py",
    "DefFileGenerator/extractors/excel.py",
    "DefFileGenerator/extractors/html.py",
    "DefFileGenerator/extractors/mapper.py",
    "DefFileGenerator/extractors/markdown.py",
    "DefFileGenerator/extractors/ocr.py",
    "DefFileGenerator/extractors/pdf.py",
    "DefFileGenerator/extractors/security.py",
    "DefFileGenerator/extractors/structured.py",
    "DefFileGenerator/extractors/yaml_sunspec.py",
    "DefFileGenerator/io_utils.py",
    "DefFileGenerator/dataset_knowledge.json",
    "DefFileGenerator/semantics/__init__.py",
    "DefFileGenerator/semantics/auditor.py",
    "DefFileGenerator/semantics/metrology.py",
    "DefFileGenerator/semantics/packs/__init__.py",
    "DefFileGenerator/semantics/packs/bess_bms.py",
    "DefFileGenerator/semantics/packs/commands_status.py",
    "DefFileGenerator/semantics/packs/drives_io.py",
    "DefFileGenerator/semantics/packs/evse.py",
    "DefFileGenerator/semantics/packs/hvac_thermal.py",
    "DefFileGenerator/semantics/packs/meters_pq.py",
    "DefFileGenerator/semantics/packs/pv_inverter.py",
    "DefFileGenerator/semantics/packs/weather_sensors.py",
    "DefFileGenerator/semantics/rules.py",
    "DefFileGenerator/semantics/tags.py",
    "DefFileGenerator/semantics/trainer.py",
    "DefFileGenerator/sunspec/data/models.json",
    "DefFileGenerator/vendors/__init__.py",
    "DefFileGenerator/vendors/_base.py",
    "DefFileGenerator/vendors/data/carlogavazzi.json",
    "DefFileGenerator/vendors/data/classic.json",
    "DefFileGenerator/vendors/data/dyness.json",
    "DefFileGenerator/vendors/data/foxess.json",
    "DefFileGenerator/vendors/data/goodwe.json",
    "DefFileGenerator/vendors/data/mars.json",
    "DefFileGenerator/vendors/data/range_consolidator.json",
    "DefFileGenerator/vendors/data/sma.json",
    "DefFileGenerator/vendors/data/x7.json",
    "DefFileGenerator/virtual_lab/fault_injection.py",
    "DefFileGenerator/virtual_lab/live_prober.py",
    "DefFileGenerator/virtual_lab/modbus_sim.py",
    "DefFileGenerator/virtual_lab/definition_pollers.py",
    "DefFileGenerator/virtual_lab/live_constants.py",
    "DefFileGenerator/virtual_lab/live_engine.py",
    "DefFileGenerator/virtual_lab/live_errors.py",
    "DefFileGenerator/virtual_lab/live_results.py",
    "DefFileGenerator/virtual_lab/live_verify.py",
    "DefFileGenerator/virtual_lab/loopback_verify.py",
    "DefFileGenerator/virtual_lab/modbus_crc.py",
    "DefFileGenerator/virtual_lab/modbus_transport.py",
    "DefFileGenerator/virtual_lab/register_codec.py",
    "DefFileGenerator/virtual_lab/sim_client.py",
    "DefFileGenerator/virtual_lab/sim_self_test.py",
    "DefFileGenerator/virtual_lab/sim_server.py",
    "DefFileGenerator/wiring_illustrations.py",
    "web/__init__.py",
    "web/app.py",
    "web/middleware.py",
    "web/routers/__init__.py",
    "web/routers/catalog.py",
    "web/routers/convert.py",
    "web/routers/inspector.py",
    "web/routers/lab.py",
    "web/routers/system.py",
    "web/routers/validation.py",
    "web/schemas.py",
    "web/services/__init__.py",
    "web/services/documents.py",
    "web/services/hooks.py",
    "web/services/lab.py",
    "web/services/library_cache.py",
    "web/sunspec.py",
    "web/versions_discovery.py",
    "web/wiring_bundle.py",
    "web/static/app.js",
    "web/static/index.html",
    "web/static/styles.css",
}


# Import directly from the newly built wheel. A developer checkout can otherwise
# hide a runtime dependency on scripts/ when rendering the first diagram.
WHEEL_WIRING_PROBE = r"""
import sys
from pathlib import Path

wheel = Path(sys.argv[1]).resolve()
sys.path.insert(0, str(wheel))
sys.modules["scripts"] = None
from PIL import Image
from DefFileGenerator import wiring_illustrations
from DefFileGenerator.project_layout import ProjectLayout
from web import app, wiring_bundle

for module in (app, wiring_bundle, wiring_illustrations):
    if not Path(module.__file__).is_relative_to(wheel):
        raise RuntimeError(f"Expected a wheel import, got {module.__file__}")

root = Path.cwd()
app._library_layout = lambda: ProjectLayout(root)
csv = root / "production/Example/M1/WebdynSunPM/MET_Example_M1_Generic.csv"
csv.parent.mkdir(parents=True)
csv.write_bytes(b"Modbus;Meter;Example;M1;;;;;;;\r\n1;3;0;U16;;Value;value;1;0;;4\r\n")
png, _ = wiring_bundle._resolve_range_diagram_for_csv(csv)
if png is None:
    raise RuntimeError("Missing wiring image")
with Image.open(png) as image:
    if image.format != "PNG" or image.size != (1200, 700):
        raise RuntimeError("Unexpected wiring image")
    image.verify()
"""


@dataclass
class CheckResult:
    name: str
    passed: bool
    duration_s: float
    detail: str


def _resolve_tool(name: str) -> list[str] | None:
    """Resolve a CLI tool from the active Python environment or PATH."""
    py_dir = Path(sys.executable).parent
    for candidate in (py_dir / f"{name}.exe", py_dir / name):
        if candidate.is_file():
            return [str(candidate)]
    found = shutil.which(name)
    if found:
        return [found]
    return None


def _run_cmd(
    name: str,
    cmd: list[str],
    env: dict[str, str],
) -> CheckResult:
    """Execute a subprocess check in REPO_ROOT and return structured outcome."""
    print(f"\n==> [{name}] {' '.join(cmd)}")
    start = time.monotonic()
    proc = subprocess.run(cmd, cwd=str(REPO_ROOT), env=env, text=True, timeout=2700)
    elapsed = time.monotonic() - start
    passed = proc.returncode == 0
    detail = "PASS" if passed else f"FAIL (exit {proc.returncode})"
    return CheckResult(name=name, passed=passed, duration_s=elapsed, detail=detail)


def _stage_package_source(stage_dir: Path) -> None:
    """Copy minimal package source tree into stage_dir so wheel builds stay sandbox-safe."""
    ignore = shutil.ignore_patterns("__pycache__", "*.py[cod]", ".pytest_cache", ".mypy_cache")
    for rel_file in (
        "pyproject.toml",
        "README.md",
        "LICENSE",
        "generate_webdyn_def.py",
        "doc_to_webdyn.py",
    ):
        src = REPO_ROOT / rel_file
        if src.is_file():
            shutil.copy2(src, stage_dir / rel_file)
    for rel_dir in ("DefFileGenerator", "web"):
        src_dir = REPO_ROOT / rel_dir
        if src_dir.is_dir():
            shutil.copytree(src_dir, stage_dir / rel_dir, ignore=ignore)


def _check_wheel(env: dict[str, str], temp_dir: Path) -> CheckResult:
    """Build a wheel into temp_dir and verify packaged runtime assets."""
    name = "Wheel Packaging"
    wheel_dir = temp_dir / "dist"
    stage_dir = temp_dir / "pkg_src"
    wheel_dir.mkdir(parents=True, exist_ok=True)
    stage_dir.mkdir(parents=True, exist_ok=True)
    _stage_package_source(stage_dir)

    uv_cmd = _resolve_tool("uv")
    if importlib.util.find_spec("pip") is not None:
        cmd = [
            sys.executable,
            "-m",
            "pip",
            "wheel",
            str(stage_dir),
            "--no-deps",
            "--no-build-isolation",
            "--wheel-dir",
            str(wheel_dir),
        ]
    elif importlib.util.find_spec("setuptools") is not None:
        cmd = [
            sys.executable,
            "-c",
            "import sys; from setuptools import build_meta; build_meta.build_wheel(sys.argv[1])",
            str(wheel_dir),
        ]
    elif uv_cmd is not None:
        cmd = [
            *uv_cmd,
            "build",
            "--wheel",
            "--no-build-isolation",
            "--python",
            sys.executable,
            "--out-dir",
            str(wheel_dir),
            str(stage_dir),
        ]
    else:
        return CheckResult(name, False, 0.0, "FAIL (no pip, setuptools, or uv found)")

    print(f"\n==> [{name}] {' '.join(cmd)}")
    start = time.monotonic()
    proc = subprocess.run(
        cmd, cwd=str(stage_dir), env=env, capture_output=True, text=True, timeout=180
    )
    elapsed = time.monotonic() - start
    if proc.returncode != 0:
        print(proc.stdout)
        print(proc.stderr)
        return CheckResult(name, False, elapsed, f"FAIL (wheel build exit {proc.returncode})")

    wheels = list(wheel_dir.glob("*.whl"))
    if len(wheels) != 1:
        return CheckResult(name, False, elapsed, f"FAIL (expected 1 wheel, found {len(wheels)})")

    with zipfile.ZipFile(wheels[0]) as archive:
        packaged = set(archive.namelist())
        missing = sorted(REQUIRED_WHEEL_FILES - packaged)
        bundled_tests = sorted(
            p for p in packaged if p.startswith(("tests/", "DefFileGenerator/tests/"))
        )
    if missing:
        return CheckResult(name, False, elapsed, f"FAIL (missing files: {missing})")
    if bundled_tests:
        return CheckResult(
            name, False, elapsed, f"FAIL (unexpected test files: {bundled_tests[:3]})"
        )
    smoke = subprocess.run(
        [sys.executable, "-I", "-c", WHEEL_WIRING_PROBE, str(wheels[0])],
        cwd=temp_dir,
        env=env,
        timeout=60,
    )
    elapsed = time.monotonic() - start
    if smoke.returncode:
        return CheckResult(name, False, elapsed, "FAIL (wheel wiring probe)")
    return CheckResult(name, True, elapsed, f"PASS ({wheels[0].name})")


def main() -> int:
    parser = argparse.ArgumentParser(description="Run DefFileGenerator verification gates.")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument(
        "--quick",
        action="store_true",
        help="Run fast lint, typecheck, security, JS contracts, and targeted tests (default).",
    )
    mode.add_argument(
        "--full",
        action="store_true",
        help="Run all quick checks plus production 5-pillar audit, wheel check, and full pytest.",
    )
    parser.add_argument("--report", type=Path, help="Write gate and pytest evidence to JSON.")
    args = parser.parse_args()
    is_full = bool(args.full)

    env = os.environ.copy()
    env["PYTHONPATH"] = str(REPO_ROOT)

    results: list[CheckResult] = []
    with tempfile.TemporaryDirectory(prefix="dfg_verify_") as tmp_str:
        tmp_dir = Path(tmp_str)
        mypy_cache = tmp_dir / "mypy_cache"
        env["COVERAGE_FILE"] = str(tmp_dir / ".coverage")

        # 1. CLI entrypoint (strict RuntimeWarning check)
        results.append(
            _run_cmd(
                "CLI Version",
                [
                    sys.executable,
                    "-W",
                    "error::RuntimeWarning",
                    "-m",
                    "DefFileGenerator.main",
                    "--version",
                ],
                env,
            )
        )

        # 2. Repository hygiene & SSOT guard
        results.append(
            _run_cmd(
                "Repo Hygiene",
                [sys.executable, "scripts/dev_actions.py", "repo-hygiene"],
                env,
            )
        )

        # 3. Web DOM parity & Frontend JS contracts
        results.append(
            _run_cmd(
                "Web DOM Parity",
                [sys.executable, "scripts/verify_web_dom.py"],
                env,
            )
        )
        node_cmd = _resolve_tool("node")
        if node_cmd is None:
            results.append(
                CheckResult("Frontend JS Contracts", False, 0.0, "FAIL (node not found)")
            )
        else:
            results.append(
                _run_cmd(
                    "Frontend JS Contracts",
                    [
                        *node_cmd,
                        "tests/interface_frontend_contracts.js",
                        "web/static/app.js",
                    ],
                    env,
                )
            )

        # 3. Ruff lint & format
        ruff_cmd = _resolve_tool("ruff") or [sys.executable, "-m", "ruff"]
        results.append(_run_cmd("Ruff Lint", [*ruff_cmd, "check", "--no-cache", "."], env))
        results.append(
            _run_cmd("Ruff Format", [*ruff_cmd, "format", "--check", "--no-cache", "."], env)
        )

        # 4. Mypy typecheck
        results.append(
            _run_cmd(
                "Mypy Typecheck",
                [
                    sys.executable,
                    "-m",
                    "mypy",
                    "--no-incremental",
                    "--cache-dir",
                    str(mypy_cache),
                    "--config-file",
                    "pyproject.toml",
                    "DefFileGenerator",
                    "web",
                ],
                env,
            )
        )

        # 5. Bandit security scan
        bandit_cmd = _resolve_tool("bandit") or [sys.executable, "-m", "bandit"]
        results.append(
            _run_cmd(
                "Bandit Security",
                [*bandit_cmd, "-r", "DefFileGenerator", "web", "scripts", "-ll"],
                env,
            )
        )

        # 6. Targeted vs Full tests & production gates
        pytest_basetemp = str(tmp_dir / "pytest_tmp")
        junit = tmp_dir / "tests.xml"
        coverage = tmp_dir / "coverage.json"
        if is_full:
            uv_cmd = _resolve_tool("uv")
            if uv_cmd is not None and (REPO_ROOT / "uv.lock").is_file():
                results.append(
                    _run_cmd("UV Lock Check", [*uv_cmd, "lock", "--check", "--offline"], env)
                )
            results.append(
                _run_cmd(
                    "Production 5 Pillars",
                    [sys.executable, "scripts/validate_production.py"],
                    env,
                )
            )
            results.append(_check_wheel(env, tmp_dir))
            results.append(
                _run_cmd(
                    "Pytest Full + Coverage",
                    [
                        sys.executable,
                        "-m",
                        "pytest",
                        "-p",
                        "no:cacheprovider",
                        "--basetemp",
                        pytest_basetemp,
                        "--cov=DefFileGenerator",
                        "--cov=web",
                        "--cov-fail-under=75",
                        "--cov-report=term-missing",
                        f"--cov-report=json:{coverage}",
                        f"--junitxml={junit}",
                    ],
                    env,
                )
            )
        else:
            missing_fast = [t for t in FAST_TEST_FILES if not (REPO_ROOT / t).is_file()]
            if missing_fast:
                results.append(
                    CheckResult(
                        "Fast Regression Tests",
                        False,
                        0.0,
                        f"FAIL (missing test files: {missing_fast})",
                    )
                )
            else:
                results.append(
                    _run_cmd(
                        "Fast Regression Tests",
                        [
                            sys.executable,
                            "-m",
                            "pytest",
                            "-p",
                            "no:cacheprovider",
                            "--basetemp",
                            pytest_basetemp,
                            *FAST_TEST_FILES,
                        ],
                        env,
                    )
                )

        if args.report:
            suites: dict[str, int] = {}
            failed, skipped = [], 0
            if junit.exists():
                for case in parse(junit).iter("testcase"):
                    module = case.get("classname", "").removeprefix("tests.").split(".")[0]
                    if case.find("skipped") is not None:
                        skipped += 1
                    elif case.find("error") is not None or case.find("failure") is not None:
                        failed.append(f"{module}::{case.get('name')}")
                    else:
                        suites[module] = suites.get(module, 0) + 1
            totals = json.loads(coverage.read_bytes())["totals"] if coverage.exists() else {}
            evidence = dict(
                checks=[asdict(r) for r in results],
                suites=suites,
                passed=sum(suites.values()),
                skipped=skipped,
                failed_tests=failed,
                coverage=totals,
            )
            args.report.write_text(json.dumps(evidence, indent=2), encoding="utf-8")

    print("\n" + "=" * 78)
    print(f"VERIFICATION SUMMARY ({'FULL' if is_full else 'QUICK'} MODE) - {REPO_ROOT.name}")
    print("=" * 78)
    print(f"{'Gate':<28} {'Status':<10} {'Time':>8}  Details")
    print("-" * 78)
    all_ok = True
    for res in results:
        status = "PASS" if res.passed else "FAIL"
        if not res.passed:
            all_ok = False
        print(f"{res.name:<28} {status:<10} {res.duration_s:>7.2f}s  {res.detail}")
    print("=" * 78)
    return 0 if all_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
