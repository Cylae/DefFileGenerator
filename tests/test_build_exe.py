"""
Automated tests for Windows executable build system and PyInstaller configuration.

Validates:
1. `DefFileGenerator.spec` file structure and syntax.
2. `build_exe.py` argument parsing and helper functions (version extraction, sha256).
3. Environment variable target resolution.
"""

from __future__ import annotations

import ast
import hashlib
import os
import re
import sys
from pathlib import Path
from unittest.mock import patch

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
SPEC_FILE = REPO_ROOT / "DefFileGenerator.spec"
BUILD_SCRIPT = REPO_ROOT / "build_exe.py"


def test_spec_file_exists_and_parses() -> None:
    """Verify DefFileGenerator.spec exists and contains required targets and collections."""
    assert SPEC_FILE.is_file(), "DefFileGenerator.spec must exist at repository root"
    content = SPEC_FILE.read_text(encoding="utf-8")

    # Target identifiers
    assert "DefFileGenerator-GUI" in content
    assert "deffilegen" in content

    # Package collections
    assert "customtkinter" in content
    assert "openpyxl" in content
    assert "pdfplumber" in content
    assert "pypdfium2" in content
    assert "defusedxml" in content

    # Python syntax verification
    compiled = compile(content, str(SPEC_FILE), "exec")
    assert compiled is not None


def test_build_script_helpers(tmp_path: Path) -> None:
    """Test helper functions in build_exe.py."""
    sys.path.insert(0, str(REPO_ROOT))
    import build_exe

    # Version extraction
    version = build_exe.get_project_version()
    assert version != "0.0.0"
    assert "." in version

    # SHA-256 calculation
    test_file = tmp_path / "sample.bin"
    test_file.write_bytes(b"WebdynSunPM DefFileGenerator Test Binary Payload")
    expected_sha = hashlib.sha256(b"WebdynSunPM DefFileGenerator Test Binary Payload").hexdigest()
    actual_sha = build_exe.compute_sha256(test_file)
    assert actual_sha == expected_sha


def test_build_script_cli_argument_parsing() -> None:
    """Test command-line argument parsing in build_exe.py."""
    sys.path.insert(0, str(REPO_ROOT))
    import build_exe

    with patch("sys.argv", ["build_exe.py", "--target", "gui", "--no-clean", "--zip"]):
        with patch.object(build_exe, "run_pyinstaller") as mock_run:
            with patch.object(build_exe, "verify_build", return_value=True):
                with patch.object(build_exe, "generate_checksums"):
                    with patch.object(build_exe, "create_zip_archive"):
                        build_exe.main()
                        mock_run.assert_called_once_with("gui")


def test_workflow_file_syntax() -> None:
    """Verify .github/workflows/build-exe.yml contains required CI/CD definitions."""
    workflow_path = REPO_ROOT / ".github" / "workflows" / "build-exe.yml"
    assert workflow_path.is_file(), "build-exe.yml must exist"
    content = workflow_path.read_text(encoding="utf-8")

    assert "runs-on: windows-latest" in content
    assert "build_exe.py" in content
    assert "softprops/action-gh-release" in content
    assert "actions/upload-artifact" in content


def _extract_spec_list(spec_content: str, var_name: str) -> set[str]:
    """Extract string entries from a top-level list assignment in DefFileGenerator.spec via AST."""
    tree = ast.parse(spec_content, filename=str(SPEC_FILE))
    for node in tree.body:
        if isinstance(node, ast.Assign):
            for target in node.targets:
                if isinstance(target, ast.Name) and target.id == var_name:
                    if isinstance(node.value, ast.List):
                        return {
                            elt.value
                            for elt in node.value.elts
                            if isinstance(elt, ast.Constant) and isinstance(elt.value, str)
                        }
    raise AssertionError(f"{var_name} list not found in DefFileGenerator.spec")


def _extract_spec_hiddenimports(spec_content: str) -> set[str]:
    """Extract string entries from collected_hiddenimports in DefFileGenerator.spec via AST."""
    return _extract_spec_list(spec_content, "collected_hiddenimports")


def _discover_runtime_modules(package_root: Path) -> set[str]:
    """Discover all runtime Python modules under DefFileGenerator/ (excluding tests and caches)."""
    modules: set[str] = set()
    for dirpath, dirnames, filenames in os.walk(package_root):
        dirnames[:] = sorted(d for d in dirnames if d not in ("tests", "__pycache__"))
        rel_dir = Path(dirpath).relative_to(package_root.parent)
        for fname in sorted(filenames):
            if not fname.endswith(".py"):
                continue
            stem = fname[:-3]
            if stem == "__init__":
                mod_name = ".".join(rel_dir.parts)
            else:
                mod_name = ".".join((*rel_dir.parts, stem))
            modules.add(mod_name)
    return modules


def test_spec_covers_all_runtime_modules_and_assets() -> None:
    """Verify every runtime Python module under DefFileGenerator/ is in collected_hiddenimports."""
    content = SPEC_FILE.read_text(encoding="utf-8")
    spec_hiddenimports = _extract_spec_hiddenimports(content)
    expected_modules = _discover_runtime_modules(REPO_ROOT / "DefFileGenerator")

    missing = sorted(expected_modules - spec_hiddenimports)
    assert not missing, (
        f"Runtime modules missing from DefFileGenerator.spec hiddenimports: {missing}"
    )

    assert "dataset_knowledge.json" in content
    assert "lxml" in content
    assert "pydantic" in content
    assert 'web", "static"' in content or "web/static" in content


def test_spec_covers_all_web_modules_in_cli_hiddenimports() -> None:
    """Verify CLI_WEB_HIDDENIMPORTS covers every runtime module under web/ plus modular targets."""
    content = SPEC_FILE.read_text(encoding="utf-8")
    cli_web = _extract_spec_list(content, "CLI_WEB_HIDDENIMPORTS")
    discovered_web = _discover_runtime_modules(REPO_ROOT / "web")
    missing_web = sorted(discovered_web - cli_web)
    assert not missing_web, f"Web modules missing from CLI_WEB_HIDDENIMPORTS: {missing_web}"
    assert {
        "web",
        "web.app",
        "web.middleware",
        "web.schemas",
        "web.sunspec",
        "web.versions_discovery",
        "web.wiring_bundle",
    }.issubset(cli_web)


def test_verify_build_cli_smoke_timeout_and_diagnostics(tmp_path: Path, capsys) -> None:
    """Verify verify_build('cli') uses timeout >= 60s and reports both stdout and stderr."""
    sys.path.insert(0, str(REPO_ROOT))
    import subprocess

    import build_exe

    cli_exe = tmp_path / "deffilegen.exe"
    cli_exe.write_bytes(b"MZ" + b"\x00" * 1024)

    fake_proc = subprocess.CompletedProcess(
        args=[str(cli_exe), "--version"],
        returncode=2,
        stdout="partial stdout banner",
        stderr="missing hidden import error",
    )

    with (
        patch.object(build_exe, "DIST_DIR", tmp_path),
        patch.object(build_exe.sys, "platform", "win32"),
        patch.object(build_exe.subprocess, "run", return_value=fake_proc) as mock_run,
    ):
        passed = build_exe.verify_build("cli")

    assert passed is False
    mock_run.assert_called_once()
    assert mock_run.call_args.kwargs.get("timeout", 0) >= 60
    captured = capsys.readouterr()
    assert "partial stdout banner" in captured.out
    assert "missing hidden import error" in captured.out


def test_spec_does_not_exclude_modules_imported_at_runtime() -> None:
    """An excluded runtime import crashes the frozen GUI behind a blocking error dialog."""
    excluded = _extract_spec_list(SPEC_FILE.read_text(encoding="utf-8"), "common_excludes")
    offenders = []
    for package in ("DefFileGenerator", "web"):
        for source in sorted((REPO_ROOT / package).rglob("*.py")):
            for node in ast.walk(ast.parse(source.read_text(encoding="utf-8"))):
                if isinstance(node, ast.Import):
                    imported = [alias.name for alias in node.names]
                elif isinstance(node, ast.ImportFrom) and node.module and not node.level:
                    imported = [node.module]
                else:
                    continue
                offenders += [
                    f"{source.relative_to(REPO_ROOT).as_posix()}: {name}"
                    for name in imported
                    if name.split(".")[0] in excluded
                ]
    assert not offenders, f"DefFileGenerator.spec excludes runtime imports: {offenders}"


def test_build_workflow_filters_inputs_and_bounds_smoke_test() -> None:
    workflow = yaml.safe_load(
        (REPO_ROOT / ".github" / "workflows" / "build-exe.yml").read_text(encoding="utf-8")
    )
    push = workflow.get("on", workflow.get(True))["push"]
    assert push["tags"] == ["v*"]
    assert {
        "DefFileGenerator/**",
        "web/**",
        "docs/images/*",
        "build_exe.py",
        "DefFileGenerator.spec",
        "pyproject.toml",
        "uv.lock",
    } <= set(push["paths"])
    (bundled_docs,) = re.findall(r"for doc in (\[.*\]):", BUILD_SCRIPT.read_text(encoding="utf-8"))
    assert set(ast.literal_eval(bundled_docs)) <= set(push["paths"])
    steps = workflow["jobs"]["build-windows-exe"]["steps"]
    (smoke,) = [s for s in steps if "DefFileGenerator-GUI.exe --version" in s.get("run", "")]
    assert 0 < smoke["timeout-minutes"] <= 10
