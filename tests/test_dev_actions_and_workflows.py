"""Contract and security tests for GitHub Actions workflows, templates, and scripts/dev_actions.py."""

from __future__ import annotations

import inspect
import re
import subprocess
from pathlib import Path

import pytest
import yaml  # type: ignore[import-untyped]

from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.webdynsun_ini import verify_webdynsun_ini
from scripts import dev_actions

REPO_ROOT = Path(__file__).resolve().parents[1]
WORKFLOWS_DIR = REPO_ROOT / ".github" / "workflows"
ISSUE_TEMPLATES_DIR = REPO_ROOT / ".github" / "ISSUE_TEMPLATE"

EXPECTED_WORKFLOWS = {
    "ci.yml",
    "build-exe.yml",
    "catalog-integrity.yml",
    "pr-assistant.yml",
    "security-and-codeql.yml",
    "catalog-maintenance.yml",
    "performance-and-stress.yml",
    "release-prepare.yml",
    "zero-defect-hygiene.yml",
}


def test_all_expected_github_workflows_exist_and_parse_cleanly() -> None:
    actual = {p.name for p in WORKFLOWS_DIR.glob("*.yml")}
    assert EXPECTED_WORKFLOWS.issubset(actual)
    assert dev_actions.audit_github_workflows(REPO_ROOT) == []


def test_repo_hygiene_passes_on_repo_and_flags_violations(tmp_path: Path) -> None:
    assert dev_actions.audit_repo_hygiene(REPO_ROOT) == []

    (tmp_path / "tests" / "fixtures").mkdir(parents=True)
    (tmp_path / "sources" / "Acme").mkdir(parents=True)
    (tmp_path / "sources" / "Acme" / "~$lock.xlsx").write_bytes(b"lock")
    (tmp_path / "sources" / "Acme" / "a.txt").write_bytes(b"hello\n")
    (tmp_path / "sources" / "Acme" / "b.txt").write_bytes(b"hello\r\n")
    (tmp_path / "tests" / "test_empty.py").write_text("x = 1\n", encoding="utf-8")
    (tmp_path / "tests" / "test_big.py").write_text(
        "def test_big():\n    assert " + ("1 + " * 30000) + "0 > 0\n",
        encoding="utf-8",
    )
    (tmp_path / "tests" / "test_coverage_wave99.py").write_text(
        "def test_ok():\n    assert True\n", encoding="utf-8"
    )
    (tmp_path / "tests" / "fixtures" / "bad.pdf").write_bytes(b"%PDF-1.4\n")
    (tmp_path / "production" / "Vendor" / "Legacy_Old" / "WebdynSunPM").mkdir(parents=True)
    (tmp_path / "production" / "Vendor" / "Legacy_Old" / "WebdynSunPM" / "A.csv").write_text(
        "Modbus;Inverter;Vendor;Old;;;;;;;\n", encoding="utf-8"
    )
    (tmp_path / ".github" / "workflows").mkdir(parents=True)
    (tmp_path / ".github" / "workflows" / "ok.yml").write_text(
        "name: OK\non: [push]\npermissions:\n  contents: read\njobs:\n  b:\n    runs-on: ubuntu-latest\n    steps:\n      - run: |\n          if true; then\n            git add -A\n          fi\n",
        encoding="utf-8",
    )

    issues = dev_actions.audit_repo_hygiene(tmp_path)
    joined = "\n".join(issues)
    assert "Office lockfile must never be tracked" in joined
    assert "EOL-only duplicate text source" in joined
    assert "Zero-test file in tests/" in joined
    assert "Test asset exceeds 100 KiB limit" in joined
    assert "New ad-hoc wave/mission test file disallowed" in joined
    assert "Binary fixture not allowed under tests/" in joined
    assert "Legacy_* ranges are disallowed" in joined
    assert "blind 'git add -A/.' forbidden" in joined


def test_repo_hygiene_checks_staged_contents_and_repository_ignore_rules(tmp_path: Path) -> None:
    def git(*args: str) -> None:
        subprocess.run(["git", *args], cwd=tmp_path, check=True, capture_output=True, timeout=15)

    def write(path: str, data: bytes) -> None:
        target = tmp_path / path
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)

    git("init", "--quiet")
    write(".gitattributes", b"sources/** -text\n")
    write(".gitignore", b"/local-export.dat\n")
    write("docs/.gitignore", b"/local-cache.dat\n")
    write("local-export.dat", b"local export\n")
    write("docs/local-cache.dat", b"local cache\n")
    write("sources/Acme/registers.txt", b"source register listing\r\n")
    write("sources/Acme/manual.pdf", b"sample binary bytes\xff\n")
    write("docs/register-copy.dat", b"source register listing\n")
    write("tests/fixtures/manual-copy.dat", b"sample binary bytes\xff\n")
    workflow = (
        b"name: Hygiene\npermissions:\n  contents: read\njobs:\n  check:\n"
        b"    runs-on: ubuntu-latest\n    steps:\n      - run: python "
    )
    write(".github/workflows/ci.yml", workflow + b"tests/test_untracked.py\n")
    git(
        "add",
        "-f",
        "--",
        ".gitattributes",
        ".gitignore",
        ".github/workflows/ci.yml",
        "docs",
        "local-export.dat",
        "sources",
        "tests/fixtures/manual-copy.dat",
    )

    write(".gitignore", b"")
    write("docs/.gitignore", b"")
    write("docs/register-copy.dat", b"unrelated document\n")
    write("tests/fixtures/manual-copy.dat", b"unrelated fixture\n")
    write(".github/workflows/ci.yml", workflow + b"--version\n")
    write(".github/workflows/local.yml", b"invalid local workflow\n")
    write("tests/test_untracked.py", b"def test_untracked():\n    assert True\n")
    write("tests/test_future.py", b"def test_future():\n    assert True\n")
    git("add", "--intent-to-add", "--", "tests/test_future.py")
    write(".git/info/exclude", b".github/workflows/ci.yml\n")

    assert dev_actions.audit_repo_hygiene(tmp_path) == []
    staged = "\n".join(dev_actions.audit_repo_hygiene(tmp_path, staged=True))
    assert "local-export.dat" in staged
    assert "docs/local-cache.dat" in staged
    assert "EOL-only duplicate of archived source: docs/register-copy.dat" in staged
    assert "Duplicate of archived source: tests/fixtures/manual-copy.dat" in staged
    assert "Missing referenced test tests/test_untracked.py" in staged
    assert "local.yml" not in staged
    assert "test_future.py" not in staged
    assert (
        "Tracked file matches .gitignore (run 'git rm --cached'): .github/workflows/ci.yml"
        not in staged
    )


def test_repo_hygiene_fails_closed_when_git_index_is_corrupt(tmp_path: Path) -> None:
    subprocess.run(["git", "init", "--quiet"], cwd=tmp_path, check=True, timeout=15)
    (tmp_path / ".git" / "index").write_bytes(b"not a git index\n")

    assert dev_actions.audit_repo_hygiene(tmp_path)[0].startswith(
        "Unable to audit repository files"
    )
    assert dev_actions.audit_repo_hygiene(tmp_path, staged=True)[0].startswith(
        "Unable to audit repository files"
    )


def test_workflows_reference_existing_scripts_and_supported_python() -> None:
    script_ref_re = re.compile(r"\b(?:scripts/[A-Za-z0-9_./-]+\.py|build_exe\.py)\b")
    test_ref_re = re.compile(r"\btests/[A-Za-z0-9_./-]+\.(?:py|js|json)\b")
    for wf in sorted(WORKFLOWS_DIR.glob("*.yml")):
        raw = wf.read_text(encoding="utf-8")
        data = yaml.safe_load(raw)
        assert isinstance(data, dict), f"{wf.name} did not parse as mapping"

        # Every referenced local Python script or test file must exist in the repository.
        for script_rel in script_ref_re.findall(raw):
            assert (REPO_ROOT / script_rel).is_file(), (
                f"{wf.name} references missing script: {script_rel}"
            )
        for test_rel in test_ref_re.findall(raw):
            assert (REPO_ROOT / test_rel).is_file(), (
                f"{wf.name} references missing test file: {test_rel}"
            )

        # Verify every declared python-version is >= 3.11.
        for job_cfg in (data.get("jobs") or {}).values():
            if not isinstance(job_cfg, dict):
                continue
            matrix = (job_cfg.get("strategy") or {}).get("matrix") or {}
            for py_ver in matrix.get("python-version") or []:
                major, minor = (int(part) for part in str(py_ver).split(".")[:2])
                assert (major, minor) >= (3, 11), f"{wf.name} uses unsupported Python {py_ver}"
            for step in job_cfg.get("steps") or []:
                if not isinstance(step, dict):
                    continue
                with_block = step.get("with") or {}
                py_ver = with_block.get("python-version")
                if isinstance(py_ver, str) and not py_ver.startswith("${{"):
                    major, minor = (int(part) for part in py_ver.split(".")[:2])
                    assert (major, minor) >= (3, 11), f"{wf.name} uses unsupported Python {py_ver}"


def test_github_governance_templates_and_dependabot() -> None:
    dependabot = yaml.safe_load((REPO_ROOT / ".github" / "dependabot.yml").read_text("utf-8"))
    assert dependabot["version"] == 2
    ecosystems = {entry["package-ecosystem"] for entry in dependabot["updates"]}
    assert {"pip", "github-actions"}.issubset(ecosystems)

    pr_template = REPO_ROOT / ".github" / "PULL_REQUEST_TEMPLATE.md"
    assert pr_template.is_file()
    assert "dev_actions.py" in pr_template.read_text(encoding="utf-8")

    expected_templates = {
        "config.yml",
        "bug_report.yml",
        "feature_request.yml",
        "new_equipment_definition.yml",
    }
    actual_templates = {p.name for p in ISSUE_TEMPLATES_DIR.glob("*.yml")}
    assert expected_templates.issubset(actual_templates)
    for tpl in sorted(ISSUE_TEMPLATES_DIR.glob("*.yml")):
        parsed = yaml.safe_load(tpl.read_text(encoding="utf-8"))
        assert isinstance(parsed, dict)


def test_audit_github_workflows_rejects_missing_permissions_and_injection(tmp_path: Path) -> None:
    wf_dir = tmp_path / ".github" / "workflows"
    wf_dir.mkdir(parents=True)
    bad_wf = wf_dir / "unsafe.yml"
    bad_wf.write_text(
        "name: Unsafe\n"
        "on: [issues]\n"
        "jobs:\n"
        "  t:\n"
        "    runs-on: ubuntu-latest\n"
        "    steps:\n"
        "      - run: echo ${{ github.event.issue.title }}\n",
        encoding="utf-8",
    )
    issues = dev_actions.audit_github_workflows(tmp_path)
    assert any("missing explicit top-level 'permissions:'" in item for item in issues)
    assert any("unsafe untrusted GitHub expression" in item for item in issues)


def test_docs_audit_passes_repo_and_catches_broken_links_in_tmp(tmp_path: Path) -> None:
    path_hits, broken_links = dev_actions.audit_docs_and_paths(REPO_ROOT)
    assert path_hits == []
    assert broken_links == []

    (tmp_path / "README.md").write_text(
        'See [missing](docs/does_not_exist.md), <a href="DOCS/Input.md">case</a>, '
        "and `file:///C:/Users/alice.example/secret.txt`\n",
        encoding="utf-8",
    )
    bad_paths, bad_links = dev_actions.audit_docs_and_paths(tmp_path)
    assert len(bad_paths) == 1
    assert len(bad_links) == 2

    gh_dir = tmp_path / ".github" / "ISSUE_TEMPLATE"
    gh_dir.mkdir(parents=True)
    (gh_dir / "config.yml").write_text(
        "url: https://github.com/Cylae/DefFileGenerator/blob/main/docs/missing.md\n",
        encoding="utf-8",
    )
    _, gh_broken = dev_actions.audit_docs_and_paths(tmp_path)
    assert any(
        "github.com/Cylae/DefFileGenerator/blob/main/docs/missing.md" in item for item in gh_broken
    )


def test_audit_repo_hygiene_passes_repo_and_blocks_junk_and_oversized_fixtures(
    tmp_path: Path,
) -> None:
    assert dev_actions.audit_repo_hygiene(REPO_ROOT) == []

    (tmp_path / "sources" / "Acme").mkdir(parents=True)
    (tmp_path / "sources" / "Acme" / "~$lock.xlsx").write_bytes(b"lock")
    (tmp_path / "dup_report.json").write_text("{}", encoding="utf-8")
    (tmp_path / "tests" / "fixtures").mkdir(parents=True)
    (tmp_path / "tests" / "fixtures" / "huge.xml").write_bytes(b"x" * (300 * 1024))
    issues = dev_actions.audit_repo_hygiene(tmp_path)
    assert any("~$lock.xlsx" in item for item in issues)
    assert any("dup_report.json" in item for item in issues)
    assert any("Oversized test fixture" in item for item in issues)


def test_scaffold_range_creates_apollo_compliant_pair_and_blocks_traversal(tmp_path: Path) -> None:
    created = dev_actions.scaffold_range(
        manufacturer="AcmeTest",
        range_name="Meter_X100",
        category_code="MET",
        output_root=tmp_path,
        source_url="https://example.invalid/acme-x100.pdf",
    )
    csv_path = created / "WebdynSunPM" / "MET_AcmeTest_Meter_X100_Generic.csv"
    ini_path = created / "WebdynSun" / "MET_AcmeTest_Meter_X100_Generic.ini"
    assert csv_path.is_file()
    assert ini_path.is_file()
    assert (created / "NOTES.md").is_file()
    assert not (created / "sources").exists()

    ok, issues = verify_file_pillars(csv_path, strict_crlf=True)
    assert ok, f"Scaffolded CSV failed 5-pillar check: {issues}"
    ini_ok, ini_issues = verify_webdynsun_ini(ini_path)
    assert ini_ok, f"Scaffolded INI failed verification: {ini_issues}"

    with pytest.raises(ValueError):
        dev_actions.scaffold_range("../escape", "Range1", "MET", output_root=tmp_path)
    with pytest.raises(ValueError):
        dev_actions.scaffold_range("Valid", "bad/range", "MET", output_root=tmp_path)
    with pytest.raises(ValueError):
        dev_actions.scaffold_range("Valid", "Range1", "INVALID", output_root=tmp_path)


def test_bump_version_dry_run_and_atomic_update(tmp_path: Path) -> None:
    (tmp_path / "DefFileGenerator").mkdir()
    (tmp_path / "DefFileGenerator" / "_version.py").write_text(
        '__version__ = "0.5.0"\n', encoding="utf-8"
    )
    (tmp_path / "pyproject.toml").write_text(
        '[project]\nname = "def-file-generator"\nversion = "0.5.0"\n', encoding="utf-8"
    )

    dry = dev_actions.bump_version("0.6.0", root=tmp_path, dry_run=True)
    assert dry == {"old_version": "0.5.0", "new_version": "0.6.0", "dry_run": "True"}
    assert '"0.5.0"' in (tmp_path / "DefFileGenerator" / "_version.py").read_text(encoding="utf-8")

    real = dev_actions.bump_version("0.6.0", root=tmp_path, dry_run=False)
    assert real["new_version"] == "0.6.0"
    assert '"0.6.0"' in (tmp_path / "DefFileGenerator" / "_version.py").read_text(encoding="utf-8")
    assert 'version = "0.6.0"' in (tmp_path / "pyproject.toml").read_text(encoding="utf-8")

    with pytest.raises(ValueError):
        dev_actions.bump_version("v0.6.0", root=tmp_path)
    with pytest.raises(ValueError):
        dev_actions.bump_version("0.6", root=tmp_path)


def test_dev_actions_list_cli() -> None:
    assert dev_actions.main(["list"]) == 0


def test_docs_audit_validates_same_file_anchors_and_ignores_external_links(tmp_path: Path) -> None:
    (tmp_path / "README.md").write_text(
        "# Main Title\n\n"
        "## Valid Section\n\n"
        "- [Good](#valid-section)\n"
        "- [External](https://example.invalid/#not-a-local-heading)\n"
        "- [Broken](#missing-section)\n",
        encoding="utf-8",
    )
    bad_paths, bad_links = dev_actions.audit_docs_and_paths(tmp_path)
    assert bad_paths == []
    assert bad_links == ["README.md -> #missing-section"]


def test_governance_audit_passes_repo_and_detects_violations(tmp_path: Path) -> None:
    assert dev_actions.audit_governance(REPO_ROOT) == []

    # Build a synthetic workspace with deliberate governance & SSOT violations.
    autonomy = tmp_path / ".autonomy"
    (autonomy / "agents").mkdir(parents=True)
    (autonomy / "CHALLENGE_PROTOCOL.md").write_text("# Protocol\n", encoding="utf-8")
    (autonomy / "agents" / "roles.md").write_text("# Roles\n", encoding="utf-8")
    (autonomy / "gatekeeper_main.py").write_text(
        (REPO_ROOT / ".autonomy" / "gatekeeper_main.py").read_text(encoding="utf-8"),
        encoding="utf-8",
    )
    for agent_id in dev_actions.CANONICAL_AGENT_IDS:
        body = "\n".join(dev_actions.MANDATORY_AGENT_HEADINGS) + "\n"
        if agent_id == "cli-web-ux":
            body += "Dead ref: `DefFileGenerator/cli.py`\n"
        if agent_id == "architect":
            body = "## Scope & Owned Paths\n"
        (autonomy / "agents" / f"{agent_id}.md").write_text(body, encoding="utf-8")

    (autonomy / "backlog.json").write_text(
        '[{"id": "release", "title": "Release", "depends_on": [], '
        '"owner_agent": "architect", "challenger_agent": "architect", '
        '"acceptance_cmd": "python .autonomy/gatekeeper --clean-room", '
        '"retries": 0, "status": "VERIFIED"}]\n',
        encoding="utf-8",
    )
    (autonomy / "challenge_ledger.json").write_text(
        '{"entries": [{"id": "C1", "builder": "architect", "challenger": "architect", '
        '"status": "OPEN", "verdict": "BAD_VERDICT"}]}\n',
        encoding="utf-8",
    )
    (tmp_path / "DefFileGenerator" / "sub").mkdir(parents=True)
    (tmp_path / "DefFileGenerator" / "sub" / "mod.py").write_text("", encoding="utf-8")
    (tmp_path / "web").mkdir(parents=True)
    (tmp_path / "web" / "app.py").write_text("", encoding="utf-8")
    (tmp_path / "web" / "extra_router.py").write_text("", encoding="utf-8")
    (tmp_path / "DefFileGenerator.spec").write_text(
        'collected_hiddenimports = ["DefFileGenerator.main"]\nCLI_WEB_HIDDENIMPORTS = ["web"]\n',
        encoding="utf-8",
    )
    (tmp_path / "scripts").mkdir(parents=True)
    (tmp_path / "scripts" / "dev_actions.py").write_text(
        'REQUIRED_WHEEL_FILES = {"web/app.py"}\n', encoding="utf-8"
    )
    verify_dir = tmp_path / ".agent" / "skills" / "verification-and-e2e" / "scripts"
    verify_dir.mkdir(parents=True)
    (verify_dir / "verify_all.py").write_text(
        'REQUIRED_WHEEL_FILES = {"web/other.py"}\n', encoding="utf-8"
    )
    wf_dir = tmp_path / ".github" / "workflows"
    wf_dir.mkdir(parents=True)
    (wf_dir / "ci.yml").write_text(
        'run: |\n  required = {\n      "web/app.py",\n  }\n', encoding="utf-8"
    )

    issues = dev_actions.audit_governance(tmp_path)
    joined = "\n".join(issues)
    assert "missing mandatory section" in joined
    assert "non-existent Python module DefFileGenerator/cli.py" in joined
    assert "owner_agent == challenger_agent" in joined
    assert "builder == challenger" in joined
    assert "invalid verdict" in joined
    assert "collected_hiddenimports missing modules" in joined
    assert "CLI_WEB_HIDDENIMPORTS missing modules" in joined
    assert "REQUIRED_WHEEL_FILES drift" in joined
    assert "missing critical runtime modules" in joined
    assert "web/extra_router.py" in joined
    assert "DefFileGenerator/wiring_illustrations.py" in joined
    assert {
        "web/versions_discovery.py",
        "web/wiring_bundle.py",
        "DefFileGenerator/wiring_illustrations.py",
    }.issubset(dev_actions.REQUIRED_WHEEL_FILES)


def test_audit_secrets_passes_repo_and_flags_synthetic_secret(tmp_path: Path) -> None:
    assert dev_actions.audit_secrets(REPO_ROOT) == []

    (tmp_path / "leak.txt").write_text(
        "url=" + "https://deploy:" + "s3cr3tpass@internal.example.com/repo\n",
        encoding="utf-8",
    )
    issues = dev_actions.audit_secrets(tmp_path)
    assert len(issues) == 1
    assert "url_credentials" in issues[0]


def test_ci_and_maintenance_workflows_enforce_catalog_and_oracle_contracts() -> None:
    maint = (WORKFLOWS_DIR / "catalog-maintenance.yml").read_text(encoding="utf-8")
    assert (
        "duplicates --path production/ --report-out build/maintenance-reports/PRODUCTION_DUPLICATES.md"
        in maint
    )

    ci = (WORKFLOWS_DIR / "ci.yml").read_text(encoding="utf-8")
    assert "python -m DefFileGenerator.main catalog verify --json" in ci
    assert "tests/test_independent_oracle.py" in ci
    assert "tests/fuzz/test_hostile_manuals_fuzz.py" in ci


def _load_workflow(name: str) -> dict:
    return yaml.safe_load((WORKFLOWS_DIR / name).read_text(encoding="utf-8"))


def _triggers(workflow: dict) -> dict:
    # PyYAML resolves the bare `on` key to boolean True.
    return workflow.get("on", workflow.get(True))


def _job_commands(job: dict) -> str:
    return "\n".join(str(step.get("run", "")) for step in job.get("steps") or [])


def test_ci_checks_lock_before_installing_job_specific_extras() -> None:
    """Keep the offline lock gate with optional PDF support and a core-only audit."""
    jobs = {
        ("ci.yml", "quality-and-tests"): "dev,web,pdf,imaging",
        ("ci.yml", "windows-smoke-and-production"): "dev,web,pdf,imaging",
        ("build-exe.yml", "build-windows-exe"): "gui,web,build,pdf,imaging",
        ("catalog-integrity.yml", "catalog-provenance-and-docs"): "dev,web,pdf,imaging",
        ("catalog-maintenance.yml", "maintenance"): "dev,web,pdf,imaging",
        ("performance-and-stress.yml", "stress-and-benchmarks"): "dev,web,pdf,imaging",
        ("release-prepare.yml", "prepare-release"): "dev,web,pdf,imaging",
        ("security-and-codeql.yml", "bandit-pip-audit-and-workflow-hygiene"): "dev,web",
    }
    clean_room = _job_commands(_load_workflow("ci.yml")["jobs"]["clean-room"])
    (pin,) = re.findall(r"pip install (uv==\d+\.\d+\.\d+)\b", clean_room)
    for (name, job), extras in jobs.items():
        steps = _load_workflow(name)["jobs"][job]["steps"]
        commands = _job_commands({"steps": [step for step in steps if "if" not in step]})
        install_uv = commands.find(f"pip install {pin}")
        check = commands.find("uv lock --check --offline")
        install_project = commands.find(f'pip install -e ".[{extras}]"')
        assert 0 <= install_uv < check < install_project, f"{name}:{job}"


def _ci_ignored_files() -> list[str]:
    ignored = _triggers(_load_workflow("ci.yml"))["pull_request"]["paths-ignore"]
    listing = subprocess.run(
        ["git", "ls-files", "-z"], cwd=REPO_ROOT, capture_output=True, check=True, timeout=30
    ).stdout.decode("utf-8")
    return [
        p
        for p in listing.split("\0")
        if p in ignored or (p.startswith("docs/") and p.endswith(".md"))
    ]


def test_ci_skipped_paths_keep_their_gates_in_catalog_workflow() -> None:
    ci = _triggers(_load_workflow("ci.yml"))
    catalog_wf = _load_workflow("catalog-integrity.yml")
    catalog = _triggers(catalog_wf)
    ignored = ci["pull_request"]["paths-ignore"]
    assert ignored == ci["push"]["paths-ignore"]
    assert "workflow_dispatch" in ci

    for event in ("push", "pull_request"):
        covered = set(catalog[event]["paths"])
        for pattern in ignored:
            top = pattern.split("/", 1)[0]
            assert pattern in covered or f"{top}/**" in covered, (
                f"{pattern} skips ci.yml on {event} but does not trigger catalog-integrity.yml"
            )
    # GitHub evaluates path filters on at most 3,000 changed files. With fewer ignorable
    # files than that, a code change in an oversized diff still starts ci.yml.
    assert 0 < len(_ci_ignored_files()) < 3000
    for pattern in ignored:
        assert pattern.endswith(".md") or pattern in {
            ".autonomy/challenge_ledger.json",
            ".autonomy/state.json",
        }
        assert pattern != "README.md", "README.md is package metadata and needs full CI"

    (job,) = catalog_wf["jobs"].values()
    commands = _job_commands(job)
    for gate in (
        ".autonomy/gatekeeper --check signoff",
        "ruff format --check .",
        "dev_actions.py governance-audit",
        "dev_actions.py catalog",
        "dev_actions.py docs-audit",
        "tests/test_dev_actions_and_workflows.py",
        "tests/test_gatekeeper.py",
    ):
        assert gate in commands
    (signoff,) = [s for s in job["steps"] if "--check signoff" in str(s.get("run", ""))]
    assert "'push'" in signoff["if"] and "'pull_request'" in signoff["if"]
    assert "github.event_name" in catalog_wf["concurrency"]["group"]


def _is_windows_safe(path: str) -> bool:
    reserved = re.compile(r"(?i)(con|prn|aux|nul|com[0-9]|lpt[0-9])(\..*)?")
    return all(
        part
        and not reserved.fullmatch(part)
        and not re.search(r'[<>:"\\|?*\x00-\x1f]', part)
        and not part.endswith((".", " "))
        for part in path.split("/")
    )


def test_ci_skipped_paths_can_be_checked_out_on_windows() -> None:
    """Documentation-only changes skip the Windows job, so check their names here."""
    assert not _is_windows_safe("docs/aux.md")
    assert not _is_windows_safe("docs/a:b.md")
    assert not _is_windows_safe("docs/dir./a.md")
    assert _is_windows_safe("docs/auxiliary.md")
    files = _ci_ignored_files()
    assert [p for p in files if not _is_windows_safe(p)] == []
    assert len({p.lower() for p in files}) == len(files)


def test_tests_reading_ci_skipped_paths_run_in_catalog_workflow() -> None:
    ignored = _triggers(_load_workflow("ci.yml"))["pull_request"]["paths-ignore"]
    (job,) = _load_workflow("catalog-integrity.yml")["jobs"].values()
    covered = _job_commands(job) + inspect.getsource(dev_actions.cmd_catalog)
    names = [re.escape(Path(p).name) for p in ignored if "*" not in p]
    prefix = r"""["'](?:\.{1,2}/)*"""
    reads_skipped = re.compile(
        prefix + r"""(?:""" + "|".join(names) + r""")["']"""
        r"""|""" + prefix + r"""docs/(?!images/)[^"'\s]*["']"""
        r"""|""" + prefix + r"""docs["']\s*\)?\s*(?:/|\.joinpath\()(?!\s*["']images["'])"""
        r"""|""" + prefix + r"""\.autonomy(?:/|["'])"""
    )
    for sample in (
        'ROOT / "docs" / "index.md"',
        '(ROOT / "docs").joinpath("index.md")',
        'ROOT / "docs/process"',
        'Path("../docs/index.md")',
        'ROOT / ".autonomy/state.json"',
        'ROOT / "AGENTS.md"',
    ):
        assert reads_skipped.search(sample), sample
    assert not reads_skipped.search('ROOT / "docs" / "images"')
    tests_dir = REPO_ROOT / "tests"
    for test_file in sorted([*tests_dir.rglob("*.py"), *tests_dir.rglob("*.js")]):
        rel = test_file.relative_to(REPO_ROOT).as_posix()
        if reads_skipped.search(test_file.read_text(encoding="utf-8")):
            assert rel in covered, (
                f"{rel} reads a path skipped by ci.yml; add it to catalog-integrity.yml"
            )


def test_ci_matrix_covers_supported_range_without_redundant_legs() -> None:
    jobs = _load_workflow("ci.yml")["jobs"]
    quality = jobs["quality-and-tests"]
    legs = quality["strategy"]["matrix"]["python-version"]
    assert legs == ["3.11", "3.14"]
    assert 'requires-python = ">=3.11"' in (REPO_ROOT / "pyproject.toml").read_text("utf-8")

    clean_room = jobs["clean-room"]
    assert ".autonomy/gatekeeper --clean-room" in _job_commands(clean_room)
    cold_versions = [
        s["with"]["python-version"]
        for s in clean_room["steps"]
        if "setup-python" in s.get("uses", "")
    ]
    assert cold_versions == ["3.12"]

    def commands_for(leg: str) -> str:
        active = []
        for step in quality["steps"]:
            cond = step.get("if")
            if (
                cond is None
                or cond == f"matrix.python-version == '{leg}'"
                or (cond == "matrix.python-version != '3.11'" and leg != "3.11")
            ):
                active.append(str(step.get("run", "")))
            else:
                assert re.fullmatch(r"(always\(\) && )?matrix\.python-version [!=]= '3\.11'", cond)
        return "\n".join(active)

    primary = commands_for("3.11")
    for gate in (
        "ruff check .",
        "ruff format --check .",
        "mypy DefFileGenerator web",
        "bandit -r DefFileGenerator web scripts -ll",
        "repo-hygiene",
        "docs-audit",
        "governance-audit",
        "build_web_frontend.py --check",
        "verify_web_dom.py",
        "interface_frontend_contracts.js",
        "--cov-fail-under=75",
        "build_sdist",
    ):
        assert gate in primary
    for leg in legs:
        commands = commands_for(leg)
        for gate in (
            "pip check",
            "DefFileGenerator.main --version",
            "validate_production.py",
            "catalog verify",
        ):
            assert gate in commands
        full_runs = re.findall(r"(?m)^python -m pytest (?!.*tests/).*$", commands)
        assert len(full_runs) == 1, f"Python {leg} must run the full suite exactly once"


def test_read_only_workflows_cancel_superseded_runs_and_cache_pip() -> None:
    for name in (
        "ci.yml",
        "catalog-integrity.yml",
        "security-and-codeql.yml",
        "pr-assistant.yml",
        "zero-defect-hygiene.yml",
        "performance-and-stress.yml",
    ):
        workflow = _load_workflow(name)
        assert workflow["concurrency"]["cancel-in-progress"] is True, name
        for job_name, job in workflow["jobs"].items():
            if "pip install" not in _job_commands(job) or job_name == "clean-room":
                continue
            setups = [s["with"] for s in job["steps"] if "setup-python" in s.get("uses", "")]
            assert setups and all(s.get("cache") == "pip" for s in setups), f"{name}:{job_name}"


def test_codeql_is_gated_on_availability_with_explicit_notice() -> None:
    jobs = _load_workflow("security-and-codeql.yml")["jobs"]
    cond = jobs["codeql-analysis"]["if"]
    assert "!github.event.repository.private" in cond and "vars.CODEQL_ENABLED == 'true'" in cond
    security = jobs["bandit-pip-audit-and-workflow-hygiene"]
    assert "if" not in security
    commands = _job_commands(security)
    assert "dev_actions.py security --pip-audit" in commands
    assert "EXTERNALLY_BLOCKED" in commands
    # The notice must precede any step that can fail.
    assert "EXTERNALLY_BLOCKED" in commands.strip().splitlines()[0]


def test_regenerate_all_4tier_script_and_paired_profiles_contract() -> None:
    from scripts.regenerate_all_definitions import run_tier4_paired_profiles

    regen_script = REPO_ROOT / "scripts" / "regenerate_all_definitions.py"
    assert regen_script.is_file()
    src = inspect.getsource(dev_actions.cmd_regenerate_all)
    assert "scripts/regenerate_all_definitions.py" in src
    assert "--path" in src and '"catalog"' in src

    tier4 = run_tier4_paired_profiles(REPO_ROOT)
    assert tier4["profiles_verified"] >= 2
    assert "abb-b23.json" in tier4["profiles"]
    assert "huawei-m1.json" in tier4["profiles"]


def test_sync_or_check_staged_csvs_handles_missing_companion_ini(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from DefFileGenerator.catalog_service import resolve_companion_ini_path
    from scripts import regenerate_all_definitions as regen_mod

    monkeypatch.setattr(regen_mod, "ROOT", tmp_path)

    csv_payload = (
        b"Modbus;Inverter;TestVendor;TestModel;;;;;;;\nHolding;40001;U16;Device Status;1;;;4;;\n"
    )

    target_csv = tmp_path / "production" / "TestVendor" / "TestRange" / "WebdynSunPM" / "Test.csv"
    target_csv.parent.mkdir(parents=True, exist_ok=True)
    target_csv.write_bytes(csv_payload)

    target_ini = resolve_companion_ini_path(target_csv)
    assert not target_ini.exists()

    staged_root = tmp_path / "staged"
    staged_root.mkdir(parents=True, exist_ok=True)
    staged_csv = staged_root / "Test.csv"
    staged_csv.write_bytes(csv_payload)

    prod_by_name = {"Test.csv": target_csv}

    with pytest.raises(ValueError, match="Tier 1 drift detected"):
        regen_mod._sync_or_check_staged_csvs(
            staged_root, prod_by_name, check_only=True, label="unit-test"
        )

    checked, updated = regen_mod._sync_or_check_staged_csvs(
        staged_root, prod_by_name, check_only=False, label="unit-test"
    )
    assert checked == 1
    assert updated == 1
    assert target_ini.is_file()
    assert target_ini.read_bytes() != b""

    checked_after, updated_after = regen_mod._sync_or_check_staged_csvs(
        staged_root, prod_by_name, check_only=True, label="unit-test"
    )
    assert checked_after == 1
    assert updated_after == 0
