"""Contract and security tests for GitHub Actions workflows, templates, and scripts/dev_actions.py."""

from __future__ import annotations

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
    "jules-auto-merge.yml",
    "catalog-integrity.yml",
    "security-and-codeql.yml",
    "catalog-maintenance.yml",
    "performance-and-stress.yml",
    "pr-assistant.yml",
    "release-prepare.yml",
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


def test_wdn_share_generator_smoke_and_safety(tmp_path: Path) -> None:
    from scripts import generate_from_wdn_share as wdn_gen

    src = tmp_path / "share"
    out = tmp_path / "generated_definitions"
    (src / "Chint").mkdir(parents=True)
    (src / "Chint" / "logs").mkdir(parents=True)
    (src / "Chint" / "logs" / "ignored.csv").write_text("bad;data\n", encoding="utf-8")
    (src / "Chint" / "~$lock.csv").write_text("lock\n", encoding="utf-8")

    raw_map = (
        "Name;Register;Type;Scale;Unit\n"
        "Active Power;40001;U16;0.1;W\n"
        "Grid Frequency;40002;U16;0.01;Hz\n"
    )
    (src / "Chint" / "DTSU666_meter.csv").write_text(raw_map, encoding="utf-8")
    # Exact SHA-256 duplicate under another folder must deduplicate cleanly
    (src / "Chint" / "copy").mkdir()
    (src / "Chint" / "copy" / "DTSU666_meter_dup.csv").write_text(raw_map, encoding="utf-8")

    # HTML table extraction
    (src / "ABB").mkdir()
    (src / "ABB" / "PVS_Html_Map.html").write_text(
        "<html><body><table>"
        "<tr><th>Name</th><th>Address</th><th>Type</th><th>Scale</th><th>Unit</th></tr>"
        "<tr><td>DC Voltage</td><td>30001</td><td>U16</td><td>0.1</td><td>V</td></tr>"
        "<tr><td>AC Power</td><td>30002</td><td>U16</td><td>1</td><td>W</td></tr>"
        "</table></body></html>",
        encoding="utf-8",
    )
    # Distinct map differing only by model case must not overwrite on case-insensitive filesystems
    (src / "ABB" / "case_test").mkdir()
    (src / "ABB" / "case_test" / "pvs_html_map.csv").write_text(
        "Name;Register;Type;Scale;Unit\nGrid Current;30005;U16;0.1;A\n",
        encoding="utf-8",
    )

    with pytest.raises(ValueError, match="strictly read-only"):
        wdn_gen.generate_from_source(src, src / "out")

    summary = wdn_gen.generate_from_source(src, out, workers=2, pdf_timeout=10, clean=True)
    assert summary["generated_pairs"] == 3
    assert summary["status_counts"].get("dedup_source_sha256") == 1
    assert (out / "GENERATION_REPORT.md").is_file()
    assert (out / "generation_manifest.json").is_file()

    csvs = list((out / "WebdynSunPM").rglob("*.csv"))
    inis = list((out / "WebdynSun").rglob("*.ini"))
    assert len(csvs) == 3
    assert len(inis) == 3
    for csv_path in csvs:
        ok, issues = verify_file_pillars(csv_path, strict_crlf=True)
        assert ok, issues
    for ini_path in inis:
        ok, issues = verify_webdynsun_ini(ini_path)
        assert ok, issues


def test_wdn_share_generator_normalizes_legacy_webdyn_csv_quirks(tmp_path: Path) -> None:
    from scripts import generate_from_wdn_share as wdn_gen

    src = tmp_path / "share"
    out = tmp_path / "generated_definitions"
    (src / "SAJ").mkdir(parents=True)
    # Include standalone 'test' model slug, C1 NEL (\x85), repeated header row, STRING hyphen/bare addr, U8 _0_8/_8_8, and U16 _4
    quirky_csv = (
        b"modbusRTU;Inverter;SAJ;test;;;;;;;\r\n"
        b"Info;Info1;Info2;Info3;Info4;Name;Tag;CoeffA;CoeffB;Unit;Action\r\n"
        b"1;3;40000-2;STRING;;Serial\x85Number;;1;0;;4\r\n"
        b"2;3;36611;STRING;;Firmware;;1;0;;4\r\n"
        b"3;3;12289_8_8;U8;;HighByte;;1;0;;4\r\n"
        b"4;3;12290_0_8;U8;;LowByte;;1;0;;4\r\n"
        b"5;3;30769_4;I32;;Active Power;P_AC;1;0;W;4\r\n"
    )
    (src / "SAJ" / "SAJ_Quirk_Test.csv").write_bytes(quirky_csv)

    summary = wdn_gen.generate_from_source(src, out, workers=1, pdf_timeout=10, clean=True)
    assert summary["generated_pairs"] == 1
    csvs = list((out / "WebdynSunPM").rglob("*.csv"))
    inis = list((out / "WebdynSun").rglob("*.ini"))
    assert len(csvs) == 1
    assert len(inis) == 1
    ok, issues = verify_file_pillars(csvs[0], strict_crlf=True, check_filename=True)
    assert ok, issues
    ini_ok, ini_issues = verify_webdynsun_ini(inis[0])
    assert ini_ok, ini_issues
    body = csvs[0].read_text(encoding="utf-8")
    assert "40000_2;STRING" in body
    assert "36611_16;STRING" in body
    assert "12289_1;U8" in body
    assert "12290_0;U8" in body
    assert "30769;I32" in body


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
