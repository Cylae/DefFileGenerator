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
    assert issue["owner_agent"] == "architect"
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
    monkeypatch.setattr(gate, "review_issues", lambda *args, **kwargs: [])
    gate.save(gate.HERE / "challenge_ledger.json", {})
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

    calls.clear()
    rc_gov = gate.Run("check", check="governance").execute()
    assert rc_gov == 0
    assert any("governance-audit" in cmd for cmd in calls)

    assert gate.Run("check", check="invalid-check").execute() == 1


def test_ordered_enforces_registry_and_disjoint_challenger(gate) -> None:
    tasks = gate.ordered(gate.read(gate.HERE / "backlog.json"))
    assert all(
        t["owner_agent"] in gate.AGENT_REGISTRY
        and t["challenger_agent"] in gate.AGENT_REGISTRY
        and t["owner_agent"] != t["challenger_agent"]
        for t in tasks
    )

    bad_owner = [dict(t) for t in tasks]
    bad_owner[0]["owner_agent"] = "unknown-agent"
    with pytest.raises(ValueError, match="unknown owner_agent"):
        gate.ordered(bad_owner)

    same_via_alias = [dict(t) for t in tasks]
    same_via_alias[0]["owner_agent"] = "architecture"
    same_via_alias[0]["challenger_agent"] = "architect"
    with pytest.raises(ValueError, match="challenger_agent"):
        gate.ordered(same_via_alias)

    same_empty = [dict(t) for t in tasks]
    same_empty[0]["challenger_agent"] = ""
    with pytest.raises(ValueError, match="challenger_agent"):
        gate.ordered(same_empty)


def test_enqueue_keeps_disjoint_challenger_on_escalation(gate) -> None:
    tasks = gate.ordered(gate.read(gate.HERE / "backlog.json"))
    gate.enqueue(tasks, "Escalation challenger rotation check")
    [issue] = [t for t in tasks if t["title"] == "Escalation challenger rotation check"]
    assert issue["owner_agent"] == "remediation-debugger"
    assert issue["challenger_agent"] == "adversarial-qa"

    # Simulate an assignment where challenger was architect prior to 3rd-retry escalation.
    issue["challenger_agent"] = "architect"
    gate.enqueue(tasks, "Escalation challenger rotation check")
    gate.enqueue(tasks, "Escalation challenger rotation check")
    assert issue["retries"] == 3
    assert issue["owner_agent"] == "architect"
    assert gate.resolve_agent_id(issue["challenger_agent"]) != "architect"
    assert gate.ordered(tasks)


@pytest.mark.parametrize("verdict", ["VETO", "PENDING", "ESCALATED", "PASS"])
def test_cold_certification_requires_independent_review(gate, monkeypatch, verdict):
    monkeypatch.setattr(gate, "git", lambda *args: "" if args[0] == "status" else "abc")
    monkeypatch.setattr(
        gate.Run, "cold", lambda self, tmp: self.report.update(checks=[{"passed": True}])
    )
    entry = dict(
        candidate=gate.review_digest(),
        id="review",
        builder="architect",
        challenger="adversarial-qa",
        status="SIGNED_OFF" if verdict == "PASS" else "CHALLENGED",
        verdict=verdict,
        rounds=3,
        evidence=["pytest: 1 passed"],
        findings=[],
    )
    gate.save(gate.HERE / "challenge_ledger.json", {"entries": [entry]})
    approved = verdict == "PASS"
    assert gate.Run("clean-room").execute() == (0 if approved else 1)
    assert (gate.HERE / "DONE.json").exists() == approved
    if not approved:
        assert gate.read(gate.HERE / "backlog.json")[-1]["status"] == "BLOCKED"


@pytest.mark.parametrize(
    "changes",
    [
        {"rounds": True},
        {"rounds": 2},
        {"candidate": "stale"},
        {"evidence": [" "]},
        {"challenger": "architect"},
        {"challenger": "architecture"},
        {"findings": ["unresolved"]},
        {"verdict": "PENDING"},
        {"status": "IN_REVIEW"},
        {"builder": []},
    ],
)
def test_review_rejects_incomplete_approval(gate, changes, monkeypatch):
    monkeypatch.setattr(gate, "review_digest", lambda: "current")
    entry = dict(
        id="review",
        builder="architect",
        challenger="adversarial-qa",
        status="SIGNED_OFF",
        verdict="PASS",
        rounds=3,
        candidate="current",
        evidence=["pytest: 1 passed"],
        findings=[],
    )
    assert gate.review_issues({"entries": [entry, entry]}, certify=True)
    assert gate.review_issues({"entries": [entry | changes]}, certify=True)


def test_codex_profiles_match_registry(gate):
    import tomllib

    profiles = HERE.parent / ".codex" / "agents"
    assert {path.stem for path in profiles.glob("*.toml")} == gate.AGENT_REGISTRY
    for role in gate.AGENT_REGISTRY:
        profile = tomllib.loads((profiles / f"{role}.toml").read_text(encoding="utf-8"))
        assert profile["name"] == role and profile["description"].strip()
        instructions = profile["developer_instructions"]
        assert f".autonomy/agents/{role}.md" in instructions
        assert "As Challenger, stay read-only" in instructions
        assert "VETO" in instructions and "PENDING" in instructions


def test_working_review_allows_pending_but_blocks_veto(gate):
    entry = dict(
        id="review",
        builder="architect",
        challenger="adversarial-qa",
        status="IN_REVIEW",
        verdict="PENDING",
        rounds=1,
    )
    assert not gate.review_issues({"entries": [entry]}, certify=False)
    entry.update(status="CHALLENGED", verdict="VETO")
    assert gate.review_issues({"entries": [entry]}, certify=False)


def test_digest_cannot_bypass_signoff(gate, monkeypatch):
    monkeypatch.setattr(sys, "argv", ["gatekeeper", "--check", "signoff", "--review-digest"])
    with pytest.raises(SystemExit) as exc:
        gate.main()
    assert exc.value.code == 2


def test_clean_room_locked_deps_include_pdf_and_imaging(gate, tmp_path):
    """Full verification needs [pdf]+[imaging]; security CI stays on .[dev,web] alone."""
    seen: list[tuple[str, list[str]]] = []

    def capture(self, name, cmd, *_args, **_kwargs):
        seen.append((name, list(cmd)))
        return False  # stop after first step

    gate.Run.step = capture  # type: ignore[method-assign]
    gate.Run("clean-room").cold(tmp_path)
    assert seen, "cold() must invoke Locked dependencies"
    name, cmd = seen[0]
    assert name == "Locked dependencies"
    extras = [cmd[i + 1] for i, token in enumerate(cmd) if token == "--extra"]
    assert extras == ["web", "dev", "build", "pdf", "imaging"]
