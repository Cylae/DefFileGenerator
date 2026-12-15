"""Exercise verification state transitions without touching the actual release evidence."""

from __future__ import annotations

import importlib.util
import subprocess
import sys
from graphlib import CycleError
from pathlib import Path

import pytest

HERE = Path(__file__).resolve().parents[1] / ".autonomy"


@pytest.fixture
def gate(tmp_path, monkeypatch):
    spec = importlib.util.spec_from_file_location("gatekeeper_main", HERE / "gatekeeper_main.py")
    assert spec and spec.loader
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    folder = tmp_path / ".autonomy"
    folder.mkdir()
    for name in ("backlog.json", "state.json"):
        (folder / name).write_bytes((HERE / name).read_bytes())
    monkeypatch.setattr(module, "ROOT", tmp_path)
    monkeypatch.setattr(module, "HERE", folder)
    return module


def test_repeated_failure_creates_one_dependency_and_escalates(gate):
    tasks = gate.ordered(gate.read(gate.HERE / "backlog.json"))
    for _ in range(3):
        gate.enqueue(tasks, "Unexpected test failure")
    [issue] = [t for t in tasks if t["title"] == "Unexpected test failure"]
    assert issue["retries"] == 3 and issue["status"] == "FAILED"
    assert issue["owner_agent"] == "architecture"
    assert gate.ordered(tasks)[-1]["depends_on"].count(issue["id"]) == 1


def test_dag_rejects_cycles_unknown_ids_and_arbitrary_commands(gate):
    tasks = gate.ordered(gate.read(gate.HERE / "backlog.json"))
    with pytest.raises(ValueError):
        gate.ordered(tasks + [tasks[0]])
    tasks[0]["depends_on"] = ["release"]
    with pytest.raises(CycleError):
        gate.ordered(tasks)
    tasks[0]["depends_on"] = ["unrecognised"]
    with pytest.raises(ValueError):
        gate.ordered(tasks)
    tasks[0].update(depends_on=[], acceptance_cmd="some user input")
    with pytest.raises(ValueError):
        gate.ordered(tasks)


def test_save_preserves_previous_state_on_write_failure(gate, monkeypatch):
    path = gate.HERE / "state.json"
    previous = path.read_bytes()

    def reject(_fd):
        raise OSError("disk full")

    monkeypatch.setattr(gate.os, "fsync", reject)
    with pytest.raises(OSError, match="disk full"):
        gate.save(path, {"commit": "new"})
    assert path.read_bytes() == previous
    assert not list(path.parent.glob("*.tmp"))


def test_failed_and_timed_out_steps_are_never_passes(gate, monkeypatch):
    run = gate.Run("quick")
    assert not run.step("error", [sys.executable, "-c", "raise SystemExit(23)"])

    def timeout(*args, **kwargs):
        raise subprocess.TimeoutExpired(args[0], kwargs["timeout"])

    monkeypatch.setattr(gate.subprocess, "run", timeout)
    assert not run.step("timeout", [sys.executable, "--version"])
    assert run.failures == ["error", "timeout"]
    assert [g["exit_code"] for g in run.report["gates"]] == [23, 124]


def test_stale_commit_cannot_authorize_done(gate, monkeypatch):
    revisions = iter(("before", "after"))

    def revision(*args):
        return next(revisions) if args[0] == "rev-parse" else ""

    monkeypatch.setattr(gate, "git", revision)
    monkeypatch.setattr(gate.Run, "cold", lambda self, tmp: None)
    assert gate.Run("clean-room").execute() == 1
    assert not (gate.HERE / "DONE.json").exists()
    assert gate.read(gate.HERE / "backlog.json")[-1]["status"] == "BLOCKED"


def test_large_failure_titles_are_bounded_and_distinguishable(gate):
    tasks = gate.ordered(gate.read(gate.HERE / "backlog.json"))
    for suffix in ("a", "b"):
        gate.enqueue(tasks, "oversized" * 5000 + suffix)
    issues = [t for t in tasks if t["title"].startswith("oversizedoversized")]
    assert len(issues) == 2 and all(len(t["title"]) <= 240 for t in issues)


def test_gatekeeper_supports_virtual_lab_and_check_modes(gate, monkeypatch):
    from types import SimpleNamespace

    assert gate.SUITES["virtual-lab"] == "virtual_lab"
    assert gate.SUITES["fuzz-corpus"] == "fuzz"

    calls: list[list[str]] = []

    def fake_run(cmd, **_kwargs):
        calls.append(list(cmd))
        return SimpleNamespace(returncode=0, stdout="deadbeef\n")

    monkeypatch.setattr(gate, "git", lambda *_args: "deadbeef")
    monkeypatch.setattr(gate.subprocess, "run", fake_run)
    rc = gate.Run("check", check="audit-artifacts").execute()
    assert rc == 0
    assert any("repo-hygiene" in cmd for cmd in calls)
    assert any("docs-audit" in cmd for cmd in calls)

    assert gate.Run("check", check="invalid-check").execute() == 1
