import importlib.metadata
import os
import shutil
import site
import subprocess
import sys
import tempfile
import unittest

from DefFileGenerator import __version__

REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))


def _locate_script(name: str) -> str | None:
    """Find a console script by name preferring the active interpreter's Scripts/bin dir."""
    candidates = [os.path.dirname(sys.executable)]

    # Fallback: PATH (works when global venv is activated)
    found = shutil.which(name)
    for scripts_dir in candidates:
        for candidate in (
            os.path.join(scripts_dir, f"{name}.exe"),
            os.path.join(scripts_dir, name),
        ):
            if os.path.exists(candidate):
                return candidate
    if found:
        return found

    # User-base scripts dir (pip install --user on Windows puts scripts here).
    try:
        user_base = site.getuserbase()
        # Windows: <userbase>\PythonXY\Scripts
        ver = f"Python{sys.version_info.major}{sys.version_info.minor}"
        candidates.append(os.path.join(user_base, ver, "Scripts"))
        # Unix: <userbase>/bin
        candidates.append(os.path.join(user_base, "bin"))
    except AttributeError:
        pass

    for scripts_dir in candidates:
        for candidate in (
            os.path.join(scripts_dir, f"{name}.exe"),
            os.path.join(scripts_dir, name),
        ):
            if os.path.exists(candidate):
                return candidate

    return None


class TestPackagingAndEntrypoints(unittest.TestCase):
    def test_production_package_discovery_excludes_tests(self):
        with open(os.path.join(REPO_ROOT, "pyproject.toml"), encoding="utf-8") as config_file:
            build_config = config_file.read()

        self.assertIn("include-package-data = false", build_config)
        self.assertIn('exclude = ["tests*"]', build_config)

    def test_package_metadata(self):
        dist = importlib.metadata.distribution("def-file-generator")
        self.assertEqual(dist.metadata["Version"], __version__)
        self.assertIn("Cylae", dist.metadata["Author"])
        lic = dist.metadata.get("License-Expression") or dist.metadata.get("License", "")
        self.assertEqual(lic, "MIT")

    def test_entrypoint_defined_in_metadata(self):
        entry_points = importlib.metadata.entry_points(group="console_scripts")
        deffilegen_ep = [ep for ep in entry_points if ep.name == "deffilegen"]
        self.assertEqual(len(deffilegen_ep), 1, "Expected 'deffilegen' console script entry point")
        self.assertEqual(deffilegen_ep[0].value, "DefFileGenerator.main:main")

    def test_deffilegen_cli_version_via_module(self):
        res = subprocess.run(
            [sys.executable, "-m", "DefFileGenerator.main", "--version"],
            capture_output=True,
            text=True,
            check=True,
        )
        self.assertIn(f"deffilegen {__version__}", res.stdout)

    def test_deffilegen_cli_help(self):
        res = subprocess.run(
            [sys.executable, "-m", "DefFileGenerator.main", "--help"],
            capture_output=True,
            text=True,
            check=True,
        )
        self.assertIn("usage: deffilegen", res.stdout)
        self.assertIn("extract", res.stdout)
        self.assertIn("generate", res.stdout)
        self.assertIn("validate", res.stdout)
        self.assertIn("run", res.stdout)

    def test_deffilegen_executable_in_environment(self):
        exe_path = _locate_script("deffilegen")

        self.assertIsNotNone(
            exe_path,
            "deffilegen console script executable should be present in the Python environment",
        )
        if exe_path:
            res = subprocess.run(
                [exe_path, "--version"],
                capture_output=True,
                text=True,
                check=True,
            )
            self.assertIn(f"deffilegen {__version__}", res.stdout)

    def test_gui_direct_script_entrypoint(self):
        gui_path = os.path.join(REPO_ROOT, "DefFileGenerator", "gui.py")
        res = subprocess.run(
            [sys.executable, gui_path, "--version"],
            capture_output=True,
            text=True,
            check=True,
        )
        self.assertIn(f"deffilegen-gui {__version__}", res.stdout)

    def test_mypy_typecheck_passes(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            res = subprocess.run(
                [
                    sys.executable,
                    "-m",
                    "mypy",
                    "--no-incremental",
                    "--cache-dir",
                    tmpdir,
                    "--config-file",
                    os.path.join(REPO_ROOT, "pyproject.toml"),
                    os.path.join(REPO_ROOT, "DefFileGenerator"),
                    os.path.join(REPO_ROOT, "generate_webdyn_def.py"),
                ],
                capture_output=True,
                text=True,
            )
            self.assertEqual(
                res.returncode, 0, f"mypy typecheck failed:\n{res.stdout}\n{res.stderr}"
            )


def test_cli_install_keeps_desktop_dependencies_optional():
    import tomllib
    from pathlib import Path

    project = tomllib.loads((Path(REPO_ROOT) / "pyproject.toml").read_text(encoding="utf-8"))[
        "project"
    ]
    for name in ("customtkinter", "darkdetect"):
        assert not any(dep.startswith(name) for dep in project["dependencies"])
        assert any(dep.startswith(name) for dep in project["optional-dependencies"]["gui"])


if __name__ == "__main__":
    unittest.main()
