"""Fixed command registry. Backlog entries are data, never shell commands."""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from datetime import UTC, datetime
from graphlib import TopologicalSorter
from pathlib import Path
from typing import Any

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
VERIFY = ".agent/skills/verification-and-e2e/scripts/verify_all.py"
COLD = "python .autonomy/gatekeeper --clean-room"
SUITES = {
    "inventory": "test_project_layout",
    "control": "test_gatekeeper",
    "cli-start": "test_project_layout",
    "hygiene": "test_dev_actions_and_workflows",
    "catalog": "test_classic_definitions_suite",
    "golden": "test_determinism",
    "modbus": "test_virtual_modbus",
    "corpus": "test_manual_corpus",
    "web-lab": "test_live_web",
    "document-limits": "test_manual_corpus",
    "mapping": "test_extractor",
    "classic": "test_webdynsun_ini",
    "spans": "test_def_gen",
    "diagnostics": "test_cli",
    "web-input": "test_web_api",
    "web-output": "test_live_web",
    "packaging": "test_packaging_and_entrypoints",
    "docs": "test_dev_actions_and_workflows",
    "batch": "test_batch_cli",
    "performance": "test_dataset_learning_and_audit",
    "web-state": "test_live_web",
    "web-containment": "test_web_api",
    "vendor-atomicity": "test_audit_wave2_regressions",
    "virtual-lab": "virtual_lab",
    "fuzz-corpus": "fuzz",
    "release": "test_gatekeeper",
}
JSON = dict[str, Any]


def save(path: Path, data: object) -> None:
    with tempfile.NamedTemporaryFile(
        "w", encoding="utf-8", newline="\n", dir=path.parent, delete=False, suffix=".tmp"
    ) as stream:
        temp = Path(stream.name)
        try:
            json.dump(data, stream, indent=2, ensure_ascii=False, allow_nan=False)
            stream.write("\n")
            stream.flush()
            os.fsync(stream.fileno())
        except BaseException:
            stream.close()
            temp.unlink(missing_ok=True)
            raise
    try:
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


def read(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def ordered(tasks: list[JSON]) -> list[JSON]:
    by_id = {task["id"]: task for task in tasks}
    if len(by_id) != len(tasks) or "release" not in by_id:
        raise ValueError("Duplicate task ID or missing release task")
    if set(SUITES).difference(by_id) or set(by_id) - {"release"} != set(
        by_id["release"]["depends_on"]
    ):
        raise ValueError("Release dependencies must include every task")
    for task in tasks:
        if (
            not re.fullmatch(r"[a-z0-9-]+", task["id"])
            or (task["id"] not in SUITES and not re.fullmatch(r"repair-[0-9a-f]{12}", task["id"]))
            or task["acceptance_cmd"] != COLD
            or not task["owner_agent"]
            or not task["title"]
            or task["status"] not in {"PENDING", "IN_PROGRESS", "BLOCKED", "FAILED", "VERIFIED"}
            or type(task["retries"]) is not int
            or task["retries"] < 0
            or not isinstance(task["depends_on"], list)
            or set(task["depends_on"]).difference(by_id)
        ):
            raise ValueError(f"Invalid task {task['id']}")
    graph = TopologicalSorter({k: t["depends_on"] for k, t in by_id.items()})
    return [by_id[key] for key in graph.static_order()]


def enqueue(tasks: list[JSON], finding: str) -> None:
    key = "repair-" + hashlib.sha256(finding.encode()).hexdigest()[:12]
    task = next((t for t in tasks if t["id"] == key), None)
    if task is None:
        task = dict(
            id=key,
            title=finding[:240],
            depends_on=[],
            owner_agent="remediation",
            acceptance_cmd=COLD,
            retries=0,
        )
        tasks.append(task)
        next(t for t in tasks if t["id"] == "release")["depends_on"].append(key)
    task["retries"] += 1
    task["status"] = "FAILED"
    if task["retries"] >= 3:
        task["owner_agent"] = "architecture"


def git(*args: str) -> str:
    return subprocess.check_output(["git", *args], cwd=ROOT, timeout=30, text=True).strip()


class Run:
    def __init__(self, mode: str, check: str | None = None):
        self.mode = mode
        self.check = check
        self.env = {**os.environ, "PYTHONUTF8": "1", "PYTHONUNBUFFERED": "1"}
        for name in (
            "PYTHONPATH",
            "PYTHONHOME",
            "PYTEST_ADDOPTS",
            "VIRTUAL_ENV",
            "ENABLE_NETWORK_SHARE_TESTS",
            "COVERAGE_FILE",
            "COVERAGE_PROCESS_START",
        ):
            self.env.pop(name, None)
        self.log = HERE / "logs" / f"{mode}-{time.time_ns()}.log"
        self.log.parent.mkdir(exist_ok=True)
        self.log.touch(exist_ok=False)
        self.report: JSON = dict(
            mode=mode, log=self.log.relative_to(ROOT).as_posix(), status="IN_PROGRESS", gates=[]
        )
        self.failures: list[str] = []

    def step(self, name: str, cmd: list[str], cwd: Path = ROOT, timeout: int = 300) -> bool:
        print(f"Running {name}", flush=True)
        start = time.monotonic()
        with self.log.open("ab") as log:
            log.write(f"\n==> {name} {cmd!r}\n".encode())
            log.flush()
            try:
                code = subprocess.run(
                    cmd,
                    env=self.env,
                    cwd=cwd,
                    timeout=timeout,
                    stdout=log,
                    stderr=subprocess.STDOUT,
                ).returncode
            except (OSError, subprocess.TimeoutExpired) as exc:
                log.write(str(exc).encode())
                code = 124 if isinstance(exc, subprocess.TimeoutExpired) else 127
        elapsed = round(time.monotonic() - start, 2)
        self.report["gates"].append(dict(name=name, exit_code=code, seconds=elapsed))
        if code:
            self.failures.append(name)
        self.checkpoint()
        print(f"{name} exited {code} in {elapsed}s", flush=True)
        return code == 0

    def checkpoint(self) -> None:
        if self.mode == "clean-room":
            name = "last_report.json"
        elif self.mode == "check" and self.check:
            name = f"logs/check-{self.check}-latest.json"
        else:
            name = f"logs/{self.mode}-latest.json"
        save(HERE / name, self.report)

    def cold(self, tmp: Path) -> None:
        venv = tmp / "env"
        self.env["UV_PROJECT_ENVIRONMENT"] = str(venv)
        self.env["UV_NO_CACHE"] = "1"
        self.env["PYTHONNOUSERSITE"] = "1"
        scripts = venv / ("Scripts" if os.name == "nt" else "bin")
        python = str(scripts / ("python.exe" if os.name == "nt" else "python"))
        if not self.step(
            "Locked dependencies",
            [
                "uv",
                "sync",
                "--locked",
                "--no-install-project",
                "--extra",
                "web",
                "--extra",
                "dev",
                "--extra",
                "build",
                "--python",
                sys.executable,
            ],
        ):
            return
        self.env["PATH"] = str(scripts) + os.pathsep + self.env["PATH"]
        self.env["VIRTUAL_ENV"] = str(venv)
        package = tmp / "package"
        package.mkdir()
        for filename in (
            "pyproject.toml",
            "README.md",
            "LICENSE",
            "generate_webdyn_def.py",
            "doc_to_webdyn.py",
        ):
            shutil.copyfile(ROOT / filename, package / filename)
        for folder in ("DefFileGenerator", "web"):
            shutil.copytree(
                ROOT / folder,
                package / folder,
                ignore=shutil.ignore_patterns("__pycache__", "*.pyc"),
            )
        if not self.step(
            "sdist to wheel",
            ["uv", "build", "--no-build-isolation", "--python", python, "--out-dir", str(tmp)],
            package,
        ):
            return
        (wheel,) = tmp.glob("*.whl")
        if not self.step(
            "Install wheel",
            ["uv", "pip", "install", "--no-deps", "--python", python, str(wheel)],
            tmp,
        ):
            return
        self.report["wheel_sha256"] = hashlib.sha256(wheel.read_bytes()).hexdigest()
        self.step("Dependency integrity", ["uv", "pip", "check", "--python", python], tmp)
        cli = str(scripts / ("deffilegen.exe" if os.name == "nt" else "deffilegen"))
        self.step("Installed CLI", [cli, "--version"], tmp)
        source = str(ROOT / "tests/fixtures/chint_dtsu666_sample.json")
        self.step(
            "Installed conversion",
            [
                cli,
                "run",
                source,
                "-o",
                "meter.csv",
                "--manufacturer",
                "CHINT",
                "--model",
                "DTSU666",
                "--category",
                "Meter",
            ],
            tmp,
        )
        self.step("Installed validation", [cli, "validate", "meter.csv"], tmp)
        self.step(
            "Virtual Modbus lab",
            [python, "-m", "DefFileGenerator.virtual_lab.modbus_sim", "--self-test"],
            tmp,
        )
        self.step("Documentation", [python, "scripts/dev_actions.py", "docs-audit"])
        self.step(
            "Gatekeeper lint",
            [
                python,
                "-m",
                "ruff",
                "check",
                "--no-cache",
                ".autonomy/gatekeeper_main.py",
                ".autonomy/gatekeeper",
            ],
        )
        result = tmp / "checks.json"
        self.step(
            "Full verification", [python, VERIFY, "--full", "--report", str(result)], timeout=3600
        )
        if not result.is_file():
            raise ValueError("Missing verification results")
        checks = read(result)
        self.report.update(checks)
        self.failures.extend(c["name"] for c in checks["checks"] if not c["passed"])
        self.failures.extend(checks["failed_tests"])
        for suite in sorted(set(SUITES.values())):
            if not checks["suites"].get(suite):
                self.failures.append(f"No passing tests from {suite}")
        if not checks["coverage"].get("num_branches") or checks["coverage"]["percent_covered"] < 70:
            self.failures.append("Branch coverage missing or below floor")

    def execute(self) -> int:
        tasks = ordered(read(HERE / "backlog.json"))
        state = read(HERE / "state.json")
        self.report.update(commit=git("rev-parse", "HEAD"), branch=git("branch", "--show-current"))
        self.checkpoint()
        try:
            if self.mode == "staged":
                self.step(
                    "Index hygiene",
                    [sys.executable, "scripts/dev_actions.py", "repo-hygiene", "--staged"],
                )
            elif self.mode == "quick":
                self.step("Quick verification", [sys.executable, VERIFY, "--quick"], timeout=900)
            elif self.mode == "full":
                self.step(
                    "Virtual Modbus lab",
                    [
                        sys.executable,
                        "-m",
                        "DefFileGenerator.virtual_lab.modbus_sim",
                        "--self-test",
                    ],
                )
                with tempfile.TemporaryDirectory(prefix="dfg_full_") as folder:
                    result = Path(folder) / "checks.json"
                    self.step(
                        "Full verification",
                        [sys.executable, VERIFY, "--full", "--report", str(result)],
                        timeout=3600,
                    )
                    if result.is_file():
                        self.report.update(read(result))
            elif self.mode == "check":
                if self.check == "audit-artifacts":
                    self.step(
                        "Repository hygiene",
                        [sys.executable, "scripts/dev_actions.py", "repo-hygiene"],
                    )
                    self.step(
                        "Documentation audit",
                        [sys.executable, "scripts/dev_actions.py", "docs-audit"],
                    )
                elif self.check == "sandbox":
                    with tempfile.TemporaryDirectory(prefix="dfg_sandbox_") as folder:
                        self.step(
                            "Virtual Modbus lab",
                            [
                                sys.executable,
                                "-m",
                                "DefFileGenerator.virtual_lab.modbus_sim",
                                "--self-test",
                            ],
                            Path(folder),
                        )
                elif self.check == "security-fuzz":
                    self.step(
                        "Bandit security scan",
                        [
                            sys.executable,
                            "-m",
                            "bandit",
                            "-r",
                            "DefFileGenerator",
                            "web",
                            "scripts",
                            "-ll",
                        ],
                    )
                    self.step(
                        "Fuzz & virtual lab suites",
                        [
                            sys.executable,
                            "-m",
                            "pytest",
                            "-p",
                            "no:cacheprovider",
                            "-q",
                            "tests/fuzz/test_hostile_manuals_fuzz.py",
                            "tests/virtual_lab/test_closed_loop.py",
                        ],
                    )
                else:
                    raise ValueError(f"Unsupported check target: {self.check}")
            else:
                if git("status", "--porcelain"):
                    raise ValueError("Commit the candidate before cold verification")
                with tempfile.TemporaryDirectory(prefix="dfg_") as folder:
                    self.cold(Path(folder))
                if not self.failures and not self.report.get("checks"):
                    self.failures.append("Missing full gate evidence")
                if (
                    git("status", "--porcelain")
                    or git("rev-parse", "HEAD") != self.report["commit"]
                ):
                    raise ValueError("Candidate changed during verification")
        except (ValueError, OSError, subprocess.SubprocessError, KeyError) as exc:
            self.failures.append(f"Verification interrupted ({type(exc).__name__})")
            with self.log.open("a", encoding="utf-8") as log:
                print(str(exc), file=log)
            print(str(exc), file=sys.stderr)
        self.report.update(
            status="EXECUTED_FAIL" if self.failures else "EXECUTED_PASS",
            failures=self.failures,
            timestamp=datetime.now(UTC).isoformat(),
        )
        self.checkpoint()
        if self.mode == "clean-room":
            for finding in dict.fromkeys(self.failures):
                enqueue(tasks, finding)
            for task in ordered(tasks):
                if not self.failures:
                    task["status"] = "VERIFIED"
                    if task["id"] in SUITES:
                        task["evidence"] = SUITES[task["id"]]
                elif task["id"] == "release":
                    task["status"] = "BLOCKED"
            state.update(
                phase=self.report["status"],
                commit=self.report["commit"],
                branch=self.report["branch"],
                retries={t["id"]: t["retries"] for t in tasks if t["retries"]},
            )
            save(HERE / "backlog.json", ordered(tasks))
            save(HERE / "state.json", state)
            if not self.failures and all(t["status"] == "VERIFIED" for t in tasks):
                save(HERE / "DONE.json", self.report)
        print(f"{self.report['status']}  {self.log}")
        if self.failures:
            with self.log.open("rb") as stream:
                stream.seek(max(0, self.log.stat().st_size - 4000))
                print(stream.read().decode("utf-8", errors="replace"))
        return int(bool(self.failures))


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group()
    for flag in ("staged", "quick", "full", "clean-room"):
        mode.add_argument("--" + flag, dest="mode", action="store_const", const=flag)
    mode.add_argument(
        "--check",
        choices=("audit-artifacts", "sandbox", "security-fuzz"),
        help="Run a targeted hygiene, sandbox, or security-fuzz gatekeeper check.",
    )
    args = parser.parse_args()
    run_mode = "check" if args.check else (args.mode or "clean-room")
    with (HERE / "gatekeeper.lock").open("a+b") as lock:
        if os.name == "nt":
            import msvcrt

            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        return Run(run_mode, check=args.check).execute()
