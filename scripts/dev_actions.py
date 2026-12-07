#!/usr/bin/env python3
"""Unified developer & CI action runner for DefFileGenerator.

Provides one consistent command interface for both local development and GitHub
Actions workflows so CI checks and local developer actions never diverge.

Usage:
    python scripts/dev_actions.py list
    python scripts/dev_actions.py quick
    python scripts/dev_actions.py full
    python scripts/dev_actions.py catalog
    python scripts/dev_actions.py docs-audit
    python scripts/dev_actions.py security
    python scripts/dev_actions.py stress [--json-out build/bench.json]
    python scripts/dev_actions.py refresh-catalog
    python scripts/dev_actions.py refresh-wiring [--plates]
    python scripts/dev_actions.py scaffold-range --manufacturer Acme --range M100 --category MET
    python scripts/dev_actions.py bump-version 0.6.0 [--dry-run]
    python scripts/dev_actions.py release-check
"""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import tracemalloc
import zipfile
from pathlib import Path
from typing import Any
from urllib.parse import unquote

REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

SEMVER_RE = re.compile(r"^\d+\.\d+\.\d+(?:-(?:alpha|beta|rc)\.\d+)?$")
SAFE_SEGMENT_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$")
PERSONAL_PATH_RE = re.compile(
    r"alexandre\.calais|file:///+[cC]:/Users/|C:\\\\Users\\\\(?:alexandre|Cylae)|C:/Users/(?:alexandre|Cylae)",
    re.IGNORECASE,
)
UNSAFE_GH_EXPR_RE = re.compile(
    r"\$\{\{\s*github\.(?:event\.(?:issue|pull_request|comment|discussion)\.(?:title|body)|head_ref)\s*\}\}"
)
MD_LINK_RE = re.compile(r"!?\[[^\]]*\]\(([^)]+)\)")

CATEGORY_METADATA: dict[str, tuple[str, str]] = {
    "INV": ("Inverter", "INV"),
    "MET": ("Meter", "MET"),
    "BAT": ("Battery", "BAT"),
    "SEN": ("Sensor", "SEN"),
    "COM": ("Communication", "COM"),
    "OTH": ("Other", "OTH"),
}

ACTION_DESCRIPTIONS: list[tuple[str, str]] = [
    ("list", "Display all available developer actions and their purpose"),
    ("quick", "Run fast pre-commit gates (verify_all.py --quick)"),
    ("full", "Run full 11-gate verification suite (verify_all.py --full)"),
    ("catalog", "Verify 5-Pillar production catalog, deduplicated sources & manifest"),
    ("docs-audit", "Check 0 personal workstation paths and 0 broken local Markdown links"),
    ("security", "Run Bandit security scan, pip check, and GitHub workflow security hygiene"),
    ("stress", "Run Generator & SemanticValidator throughput benchmarks + 5-Pillar catalog timing"),
    ("refresh-catalog", "Rebuild CATALOG.json, MANIFEST.json, SOURCES.md & verify production"),
    ("refresh-wiring", "Regenerate all per-range topology PNGs (and optional --plates HD atlas)"),
    ("scaffold-range", "Create an Apollo-compliant <Manufacturer>/<Range>/ skeleton"),
    ("bump-version", "Atomically synchronize package version across _version.py & pyproject.toml"),
    ("release-check", "Build wheel+sdist, run isolated clean-venv smoke test & SHA-256 report"),
]


def _append_github_summary(markdown: str) -> None:
    summary_path = os.environ.get("GITHUB_STEP_SUMMARY")
    if not summary_path:
        return
    with Path(summary_path).open("a", encoding="utf-8") as handle:
        handle.write(markdown.rstrip() + "\n\n")


def _resolve_tool(name: str) -> list[str] | None:
    py_dir = Path(sys.executable).parent
    for candidate in (py_dir / f"{name}.exe", py_dir / name):
        if candidate.is_file():
            return [str(candidate)]
    found = shutil.which(name)
    return [found] if found else None


def _run(
    cmd: list[str],
    cwd: Path = REPO_ROOT,
    extra_env: dict[str, str] | None = None,
    *,
    clear_pythonpath: bool = False,
) -> int:
    env = os.environ.copy()
    if clear_pythonpath:
        env.pop("PYTHONPATH", None)
    else:
        env["PYTHONPATH"] = str(REPO_ROOT)
    if extra_env:
        env.update(extra_env)
    print(f"\n==> {' '.join(cmd)}")
    proc = subprocess.run(cmd, cwd=str(cwd), env=env, check=False)
    return proc.returncode


def cmd_list(_args: argparse.Namespace) -> int:
    print("DefFileGenerator Developer Actions (scripts/dev_actions.py)")
    print("=" * 72)
    for name, desc in ACTION_DESCRIPTIONS:
        print(f"  {name:<18} {desc}")
    print("=" * 72)
    return 0


def cmd_quick(_args: argparse.Namespace) -> int:
    return _run(
        [sys.executable, ".agent/skills/verification-and-e2e/scripts/verify_all.py", "--quick"]
    )


def cmd_full(_args: argparse.Namespace) -> int:
    return _run(
        [sys.executable, ".agent/skills/verification-and-e2e/scripts/verify_all.py", "--full"]
    )


def cmd_catalog(_args: argparse.Namespace) -> int:
    rc_val = _run([sys.executable, "scripts/validate_production.py"])
    if rc_val != 0:
        return rc_val

    with tempfile.TemporaryDirectory(prefix="dfg_catalog_") as tmp_dir:
        rc_tests = _run(
            [
                sys.executable,
                "-m",
                "pytest",
                "-p",
                "no:cacheprovider",
                "--basetemp",
                str(Path(tmp_dir) / "pytest"),
                "tests/test_definitions_redundancy.py",
                "tests/test_x7_definitions.py",
                "tests/test_foxess_layout_validator.py",
                "tests/test_paired_catalog_metadata.py",
                "-v",
            ]
        )
    if rc_tests != 0:
        return rc_tests

    prod_csvs = list((REPO_ROOT / "production").glob("*/*/WebdynSunPM/*.csv"))
    vendors = sorted({p.relative_to(REPO_ROOT / "production").parts[0] for p in prod_csvs})
    manifest = json.loads((REPO_ROOT / "sources" / "MANIFEST.json").read_text(encoding="utf-8"))
    hd_plates = list((REPO_ROOT / "docs" / "images").glob("*.png"))

    summary = (
        "### Catalog & Provenance Integrity Summary\n\n"
        "| Metric | Observed Value | Status |\n"
        "|---|---:|---|\n"
        f"| Certified `production/` CSV/INI pairs | **{len(prod_csvs)}** | PASS |\n"
        f"| Manufacturers represented | **{len(vendors)}** | PASS |\n"
        f"| SHA-256 archived source docs (`MANIFEST.json`) | **{manifest.get('total_documents', 0)}** | PASS |\n"
        f"| HD CAD wiring plates (`docs/images/`) | **{len(hd_plates)}** | PASS |\n"
    )
    print("\n" + summary)
    _append_github_summary(summary)
    return 0


def audit_docs_and_paths(root: Path = REPO_ROOT) -> tuple[list[str], list[str]]:
    """Return (personal_path_hits, broken_local_md_links) across the repository."""
    skip_dirs = {
        ".git",
        ".venv",
        "node_modules",
        "__pycache__",
        "dist",
        "build",
        "definitions_history",
        ".worktrees",
        "scratch",
    }
    text_exts = {".md", ".json", ".txt", ".py", ".html", ".yml", ".yaml", ".toml"}
    path_hits: list[str] = []

    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted(d for d in dirnames if d not in skip_dirs)
        for fname in sorted(filenames):
            candidate = Path(dirpath) / fname
            if candidate.suffix.lower() not in text_exts:
                continue
            # Exclude the regex pattern itself inside scripts/dev_actions.py and its tests.
            rel_posix = candidate.relative_to(root).as_posix()
            if rel_posix in {
                "scripts/dev_actions.py",
                "tests/test_dev_actions_and_workflows.py",
            }:
                continue
            text = candidate.read_text(encoding="utf-8", errors="ignore")
            for line_no, line in enumerate(text.splitlines(), start=1):
                if PERSONAL_PATH_RE.search(line):
                    path_hits.append(f"{rel_posix}:{line_no}: {line.strip()[:120]}")

    md_files = [
        root / "README.md",
        root / "AGENTS.md",
        root / "CHANGELOG.md",
        root / "scripts" / "README.md",
        root / "sources" / "README.md",
        root / "production" / "README.md",
        root / "production" / "SOURCES.md",
        *sorted((root / "docs").glob("*.md")),
        *sorted((root / ".agent" / "skills").glob("*/SKILL.md")),
    ]
    broken: list[str] = []
    for md in md_files:
        if not md.is_file():
            continue
        raw = md.read_text(encoding="utf-8", errors="ignore")
        stripped = re.sub(r"```.*?```", "", raw, flags=re.DOTALL)
        for match in MD_LINK_RE.finditer(stripped):
            target = match.group(1).strip().split()[0]
            if target.startswith(("http://", "https://", "mailto:", "#", "file://")):
                continue
            path_part = unquote(target.split("#", 1)[0])
            if not path_part:
                continue
            resolved = (md.parent / path_part).resolve()
            if not resolved.exists():
                broken.append(f"{md.relative_to(root).as_posix()} -> {target}")

    return path_hits, broken


def cmd_docs_audit(_args: argparse.Namespace) -> int:
    path_hits, broken_links = audit_docs_and_paths(REPO_ROOT)
    print(f"PERSONAL_PATH_HITS={len(path_hits)}")
    for item in path_hits[:25]:
        print(f"  [PATH] {item}")
    print(f"BROKEN_LOCAL_LINKS={len(broken_links)}")
    for item in broken_links[:25]:
        print(f"  [LINK] {item}")

    _append_github_summary(
        "### Documentation & Path Hygiene Audit\n\n"
        f"- Personal workstation path hits: **{len(path_hits)}**\n"
        f"- Broken local Markdown links: **{len(broken_links)}**\n"
    )
    return 0 if (not path_hits and not broken_links) else 1


def audit_github_workflows(root: Path = REPO_ROOT) -> list[str]:
    """Validate syntax, least-privilege permissions, and injection hygiene in .github/workflows."""
    import yaml

    issues: list[str] = []
    workflows_dir = root / ".github" / "workflows"
    if not workflows_dir.is_dir():
        return ["Missing .github/workflows directory"]

    for wf_path in sorted(workflows_dir.glob("*.yml")):
        rel = wf_path.relative_to(root).as_posix()
        raw = wf_path.read_text(encoding="utf-8")
        try:
            parsed = yaml.safe_load(raw)
        except Exception as exc:
            issues.append(f"{rel}: invalid YAML ({exc})")
            continue
        if not isinstance(parsed, dict):
            issues.append(f"{rel}: top-level YAML must be a mapping")
            continue
        if "permissions" not in parsed:
            issues.append(f"{rel}: missing explicit top-level 'permissions:' block")
        jobs = parsed.get("jobs")
        if not isinstance(jobs, dict) or not jobs:
            issues.append(f"{rel}: missing or empty 'jobs:' mapping")
            continue
        for job_name, job_cfg in jobs.items():
            if not isinstance(job_cfg, dict):
                continue
            for step_idx, step in enumerate(job_cfg.get("steps") or [], start=1):
                if not isinstance(step, dict):
                    continue
                run_block = step.get("run")
                if isinstance(run_block, str) and UNSAFE_GH_EXPR_RE.search(run_block):
                    issues.append(
                        f"{rel} ({job_name} step #{step_idx}): unsafe untrusted GitHub expression in run:"
                    )
    return issues


def cmd_security(args: argparse.Namespace) -> int:
    wf_issues = audit_github_workflows(REPO_ROOT)
    if wf_issues:
        for issue in wf_issues:
            print(f"[WORKFLOW-SEC] {issue}", file=sys.stderr)
        return 1
    print(
        "[WORKFLOW-SEC] All .github/workflows/*.yml passed permissions & injection hygiene checks."
    )

    if importlib.util.find_spec("pip") is not None:
        rc = _run([sys.executable, "-m", "pip", "check"])
        if rc != 0:
            return rc
    else:
        uv_cmd = _resolve_tool("uv")
        if uv_cmd is not None:
            rc = _run([*uv_cmd, "pip", "check", "--python", sys.executable])
            if rc != 0:
                return rc
        else:
            print("[WARN] Neither pip nor uv found; skipping dependency consistency check.")

    bandit_cmd = _resolve_tool("bandit") or [sys.executable, "-m", "bandit"]
    rc = _run([*bandit_cmd, "-r", "DefFileGenerator", "web", "scripts", "-ll"])
    if rc != 0:
        return rc

    if args.pip_audit:
        audit_cmd = _resolve_tool("pip-audit")
        if audit_cmd is None:
            print("[WARN] pip-audit is not installed in this environment; skipping CVE scan.")
        else:
            rc = _run([*audit_cmd, "--desc", "on"])
            if rc != 0:
                return rc
    return 0


def cmd_stress(args: argparse.Namespace) -> int:
    from DefFileGenerator.def_gen import Generator, GeneratorConfig
    from DefFileGenerator.discovery.models import (
        CanonicalEquipmentModel,
        CanonicalRegisterRecord,
        ValidationStatus,
    )
    from DefFileGenerator.discovery.semantic_validator import SemanticValidator
    from DefFileGenerator.production_governor import verify_file_pillars

    metrics: dict[str, Any] = {}
    with tempfile.TemporaryDirectory(prefix="dfg_stress_") as tmp_str:
        tmp_dir = Path(tmp_str)
        # Benchmark synthetic Generator throughput (2,000 registers -> CSV + validation)
        gen = Generator()
        synth_rows = [
            {
                "Address": str(40000 + i),
                "FC": "3",
                "Type": "U16",
                "Name": f"Stress Register {i}",
                "Unit": "W",
                "Gain": "1",
                "Offset": "0",
                "Action": "4",
            }
            for i in range(2000)
        ]
        synth_out = tmp_dir / "INV_Stress_2000.csv"
        t0 = time.perf_counter()
        gen.write_output_csv(
            str(synth_out),
            gen.process_rows(iter(synth_rows)),
            GeneratorConfig(
                manufacturer="StressVendor",
                model="M2000",
                category="Inverter",
            ),
        )
        rep = gen.validate_csv_detailed(str(synth_out), strict=True, strict_overlap=True)
        metrics["generator_2000_regs_s"] = round(time.perf_counter() - t0, 3)
        if not rep.is_valid or rep.register_count != 2000:
            print(f"[FAIL] Generator stress benchmark invalid: {rep.issues[:3]}", file=sys.stderr)
            return 1

    # Benchmark SemanticValidator at 1,000 and 4,000 registers
    validator = SemanticValidator()
    for reg_count in (1000, 4000):
        regs = [
            CanonicalRegisterRecord(
                id=f"reg_{idx}",
                name=f"Signal_{idx}",
                address=40000 + idx,
                read_fc=3,
                unit="W",
                factor=1.0,
                offset=0.0,
            )
            for idx in range(reg_count)
        ]
        model = CanonicalEquipmentModel(
            manufacturer="BenchmarkMfg",
            model=f"Synth_{reg_count}",
            registers=regs,
            total_registers=reg_count,
        )
        t0 = time.perf_counter()
        res = validator.validate(model)
        elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
        if res.status != ValidationStatus.VALIDATED_OFFLINE:
            print(
                f"[FAIL] Synthetic {reg_count}-register semantic validation returned {res.status}: "
                f"{res.blocking_issues[:3]}",
                file=sys.stderr,
            )
            return 1
        metrics[f"semantic_validator_{reg_count}_ms"] = elapsed_ms

    # Measure production 5-pillar scan timing & peak traced memory
    prod_files = sorted((REPO_ROOT / "production").glob("*/*/WebdynSunPM/*.csv"))
    tracemalloc.start()
    t0 = time.perf_counter()
    passed = 0
    for fpath in prod_files:
        ok, _ = verify_file_pillars(fpath, strict_crlf=True)
        if ok:
            passed += 1
    elapsed_prod = round(time.perf_counter() - t0, 3)
    _, peak_bytes = tracemalloc.get_traced_memory()
    tracemalloc.stop()

    metrics["production_files_checked"] = len(prod_files)
    metrics["production_files_passed"] = passed
    metrics["production_5pillar_s"] = elapsed_prod
    metrics["production_5pillar_peak_mb"] = round(peak_bytes / (1024 * 1024), 2)

    if passed != len(prod_files):
        print(
            f"[FAIL] Production 5-pillar check passed {passed}/{len(prod_files)}", file=sys.stderr
        )
        return 1

    if args.json_out:
        out_path = Path(args.json_out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json.dumps(metrics, indent=2) + "\n", encoding="utf-8")
        print(f"[BENCH] Wrote metrics JSON to {out_path}")

    summary_lines = [
        "### Stress & Performance Benchmark Summary",
        "",
        "| Benchmark | Result |",
        "|---|---:|",
        *[f"| `{key}` | `{value}` |" for key, value in metrics.items()],
    ]
    summary = "\n".join(summary_lines)
    print("\n" + summary)
    _append_github_summary(summary)
    return 0


def cmd_refresh_catalog(_args: argparse.Namespace) -> int:
    for script_cmd in (
        [sys.executable, "scripts/import_and_organize_sources.py"],
        [sys.executable, "scripts/generate_definitions_catalog.py", "--production"],
        [sys.executable, "scripts/validate_production.py"],
    ):
        rc = _run(script_cmd)
        if rc != 0:
            return rc
    return 0


def cmd_refresh_wiring(args: argparse.Namespace) -> int:
    if args.plates:
        rc = _run([sys.executable, "scripts/generate_wiring_atlas_plates.py"])
        if rc != 0:
            return rc
    return _run([sys.executable, "scripts/generate_wiring_illustrations.py"])


def scaffold_range(
    manufacturer: str,
    range_name: str,
    category_code: str,
    output_root: Path = REPO_ROOT / "production",
    source_url: str = "",
) -> Path:
    """Create an Apollo-5-Pillar-compliant directory skeleton for a new equipment range."""
    if not SAFE_SEGMENT_RE.fullmatch(manufacturer):
        raise ValueError(f"Invalid manufacturer folder name: {manufacturer!r}")
    if not SAFE_SEGMENT_RE.fullmatch(range_name):
        raise ValueError(f"Invalid range folder name: {range_name!r}")
    code = category_code.upper()
    if code not in CATEGORY_METADATA:
        raise ValueError(
            f"Unsupported category {category_code!r}; choose from {sorted(CATEGORY_METADATA)}"
        )

    cat_label, prefix = CATEGORY_METADATA[code]
    stem = f"{prefix}_{manufacturer}_{range_name}_Generic"
    range_dir = output_root / manufacturer / range_name
    pm_dir = range_dir / "WebdynSunPM"
    sun_dir = range_dir / "WebdynSun"
    pm_dir.mkdir(parents=True, exist_ok=True)
    sun_dir.mkdir(parents=True, exist_ok=True)

    csv_path = pm_dir / f"{stem}.csv"
    if not csv_path.exists():
        # Minimal valid 11-column Apollo starter row (replace with verified vendor registers).
        csv_lines = [
            f"Modbus;{cat_label};{manufacturer};{range_name};;;;;;;",
            "1;3;0;U16;;Device Status;STATUS;1.000000;0.000000;;4",
        ]
        csv_path.write_bytes(("\r\n".join(csv_lines) + "\r\n").encode("utf-8"))

    from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

    ini_path = sun_dir / f"{stem}.ini"
    if not ini_path.exists():
        ini_ok, ini_issues = convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path)
        if not ini_ok:
            raise RuntimeError(f"Failed generating companion INI: {ini_issues}")

    if source_url:
        notes_path = range_dir / "NOTES.md"
        if not notes_path.exists():
            notes_path.write_text(
                f"# {manufacturer} {range_name} — Source Reference\n\n"
                f"- **Official Reference**: {source_url}\n"
                f"- Place downloaded source files in `sources/{manufacturer}/`.\n",
                encoding="utf-8",
            )

    return range_dir


def cmd_scaffold_range(args: argparse.Namespace) -> int:
    try:
        created = scaffold_range(
            manufacturer=args.manufacturer,
            range_name=args.range,
            category_code=args.category,
            output_root=Path(args.output_root),
            source_url=args.source_url,
        )
    except ValueError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2
    print(f"[SCAFFOLDED] {created}")
    print(
        "Next steps: populate verified vendor registers in WebdynSunPM/*.csv, "
        "regenerate companion .ini, run `python scripts/validate_production.py`, "
        "and refresh wiring illustrations with `python scripts/dev_actions.py refresh-wiring`."
    )
    return 0


def bump_version(new_version: str, root: Path = REPO_ROOT, dry_run: bool = False) -> dict[str, str]:
    """Validate SemVer and synchronize version in _version.py and pyproject.toml."""
    if not SEMVER_RE.fullmatch(new_version):
        raise ValueError(f"Invalid SemVer version: {new_version!r} (expected X.Y.Z)")

    ver_file = root / "DefFileGenerator" / "_version.py"
    pyproject_file = root / "pyproject.toml"

    ver_text = ver_file.read_text(encoding="utf-8")
    py_text = pyproject_file.read_text(encoding="utf-8")

    old_match = re.search(r'__version__\s*=\s*"([^"]+)"', ver_text)
    if not old_match:
        raise RuntimeError(f"Could not find __version__ in {ver_file}")
    old_version = old_match.group(1)

    new_ver_text = re.sub(
        r'(__version__\s*=\s*")[^"]+(")', rf"\g<1>{new_version}\2", ver_text, count=1
    )
    new_py_text, py_subs = re.subn(
        r'^(version\s*=\s*")[^"]+(")',
        rf"\g<1>{new_version}\2",
        py_text,
        count=1,
        flags=re.MULTILINE,
    )
    if py_subs != 1:
        raise RuntimeError(f"Could not update version in {pyproject_file}")

    if not dry_run:
        for target, content in ((ver_file, new_ver_text), (pyproject_file, new_py_text)):
            tmp = target.with_name(f".{target.name}.{os.getpid()}.tmp")
            tmp.write_text(content, encoding="utf-8")
            os.replace(tmp, target)

    return {"old_version": old_version, "new_version": new_version, "dry_run": str(dry_run)}


def cmd_bump_version(args: argparse.Namespace) -> int:
    try:
        info = bump_version(args.version, REPO_ROOT, dry_run=args.dry_run)
    except (ValueError, RuntimeError) as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2
    mode = "DRY-RUN" if args.dry_run else "UPDATED"
    print(f"[{mode}] Version: {info['old_version']} -> {info['new_version']}")
    if not args.dry_run:
        with tempfile.TemporaryDirectory(prefix="dfg_ver_") as tmp_dir:
            return _run(
                [
                    sys.executable,
                    "-m",
                    "pytest",
                    "-p",
                    "no:cacheprovider",
                    "--basetemp",
                    str(Path(tmp_dir) / "pytest"),
                    "tests/test_version_consistency.py",
                    "-v",
                ]
            )
    return 0


def cmd_release_check(args: argparse.Namespace) -> int:
    with tempfile.TemporaryDirectory(prefix="dfg_release_") as tmp_str:
        tmp_dir = Path(tmp_str)
        rc = _run(
            [
                sys.executable,
                "-m",
                "pytest",
                "-p",
                "no:cacheprovider",
                "--basetemp",
                str(tmp_dir / "pytest"),
                "tests/test_version_consistency.py",
                "tests/test_build_exe.py",
                "-v",
            ]
        )
        if rc != 0:
            return rc

        stage_dir = tmp_dir / "pkg_src"
        stage_dir.mkdir(parents=True, exist_ok=True)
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

        out_dir = Path(args.out_dir).resolve() if args.out_dir else (tmp_dir / "dist")
        out_dir.mkdir(parents=True, exist_ok=True)
        for existing in out_dir.glob("*"):
            if existing.is_file():
                existing.unlink()

        import tarfile

        for build_fn in ("build_sdist",):
            rc = _run(
                [
                    sys.executable,
                    "-c",
                    f"import os; from setuptools import build_meta; build_meta.{build_fn}(os.environ['DFG_DIST_DIR'])",
                ],
                cwd=stage_dir,
                extra_env={"DFG_DIST_DIR": str(out_dir)},
            )
            if rc != 0:
                return rc

        sdists = sorted(out_dir.glob("*.tar.gz"))
        if len(sdists) != 1:
            print(f"[FAIL] Expected 1 sdist in {out_dir}", file=sys.stderr)
            return 1

        sdist_extract_dir = tmp_dir / "sdist_src"
        sdist_extract_dir.mkdir(parents=True, exist_ok=True)
        with tarfile.open(sdists[0], "r:gz") as tf:
            tf.extractall(sdist_extract_dir, filter="data")
        sdist_roots = [p for p in sdist_extract_dir.iterdir() if p.is_dir()]
        if len(sdist_roots) != 1:
            print(f"[FAIL] Expected 1 root dir inside sdist, found {sdist_roots}", file=sys.stderr)
            return 1
        sdist_root = sdist_roots[0]

        rc = _run(
            [
                sys.executable,
                "-c",
                "import os; from setuptools import build_meta; build_meta.build_wheel(os.environ['DFG_DIST_DIR'])",
            ],
            cwd=sdist_root,
            extra_env={"DFG_DIST_DIR": str(out_dir)},
        )
        if rc != 0:
            return rc

        wheels = sorted(out_dir.glob("*.whl"))
        if len(wheels) != 1:
            print(f"[FAIL] Expected 1 wheel in {out_dir}", file=sys.stderr)
            return 1

        required = {
            "generate_webdyn_def.py",
            "doc_to_webdyn.py",
            "DefFileGenerator/io_utils.py",
            "DefFileGenerator/dataset_knowledge.json",
            "web/__init__.py",
            "web/app.py",
            "web/static/app.js",
            "web/static/index.html",
            "web/static/styles.css",
        }
        with zipfile.ZipFile(wheels[0]) as zf:
            names = set(zf.namelist())
            missing = sorted(required - names)
            if missing:
                print(f"[FAIL] Wheel missing required runtime files: {missing}", file=sys.stderr)
                return 1
            leaked_tests = [n for n in names if n.startswith(("tests/", "DefFileGenerator/tests/"))]
            if leaked_tests:
                print(
                    f"[FAIL] Wheel unexpectedly includes tests: {leaked_tests[:5]}", file=sys.stderr
                )
                return 1

        smoke_venv = tmp_dir / "smoke_venv"
        uv_cmd = _resolve_tool("uv")
        rc = _run([sys.executable, "-m", "venv", str(smoke_venv)], cwd=tmp_dir)
        if rc != 0:
            return rc
        venv_py = (
            smoke_venv / "Scripts" / "python.exe"
            if os.name == "nt"
            else smoke_venv / "bin" / "python"
        )
        if uv_cmd is not None:
            rc = _run(
                [
                    *uv_cmd,
                    "pip",
                    "install",
                    "--python",
                    str(venv_py),
                    str(wheels[0]),
                ],
                cwd=tmp_dir,
                clear_pythonpath=True,
            )
        else:
            rc = _run(
                [str(venv_py), "-m", "pip", "install", str(wheels[0])],
                cwd=tmp_dir,
                clear_pythonpath=True,
            )
        if rc != 0:
            return rc

        # Exercise installed package, CLI, and a real fixture conversion outside the checkout
        isolation_probe = (
            "import pathlib, sys, DefFileGenerator, web; "
            "from DefFileGenerator.knowledge_miner import load_dataset_knowledge; "
            "assert pathlib.Path(DefFileGenerator.__file__).resolve().is_relative_to("
            "pathlib.Path(sys.prefix).resolve()); "
            "assert (pathlib.Path(web.__file__).resolve().parent / 'static' / 'index.html').is_file(); "
            "kb = load_dataset_knowledge(); "
            "assert kb is not None and len(kb.name_to_tag) > 10000"
        )
        rc = _run(
            [str(venv_py), "-c", isolation_probe],
            cwd=tmp_dir,
            clear_pythonpath=True,
        )
        if rc != 0:
            return rc

        cli_exe = (
            smoke_venv / "Scripts" / "deffilegen.exe"
            if os.name == "nt"
            else smoke_venv / "bin" / "deffilegen"
        )
        rc = _run([str(cli_exe), "--version"], cwd=tmp_dir, clear_pythonpath=True)
        if rc != 0:
            return rc
        fixture_json = REPO_ROOT / "tests" / "fixtures" / "chint_dtsu666_sample.json"
        if fixture_json.is_file():
            smoke_out = tmp_dir / "smoke_chint.csv"
            rc = _run(
                [
                    str(cli_exe),
                    "run",
                    str(fixture_json),
                    "-o",
                    str(smoke_out),
                    "--manufacturer",
                    "CHINT",
                    "--model",
                    "DTSU666",
                    "--category",
                    "Meter",
                ],
                cwd=tmp_dir,
                clear_pythonpath=True,
            )
            if rc != 0:
                return rc
            rc = _run(
                [str(cli_exe), "validate", str(smoke_out)], cwd=tmp_dir, clear_pythonpath=True
            )
            if rc != 0:
                return rc

        sums: list[str] = []
        for artifact in (*wheels, *sdists):
            digest = hashlib.sha256(artifact.read_bytes()).hexdigest()
            sums.append(f"{digest}  {artifact.name}")
        sums_file = out_dir / "SHA256SUMS.txt"
        sums_file.write_text("\n".join(sums) + "\n", encoding="utf-8")
        print("[RELEASE-CHECK] PASS")
        for line in sums:
            print(f"  {line}")
        _append_github_summary(
            "### Release Packaging Verification\n\n```\n" + "\n".join(sums) + "\n```\n"
        )
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="dev_actions.py",
        description="Unified local & CI developer action runner for DefFileGenerator.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("list", help="List available developer actions").set_defaults(func=cmd_list)
    sub.add_parser("quick", help="Run fast pre-commit checks").set_defaults(func=cmd_quick)
    sub.add_parser("full", help="Run full 11-gate verification suite").set_defaults(func=cmd_full)
    sub.add_parser(
        "catalog", help="Verify production catalog, CAS history, wiring bijection & manifest"
    ).set_defaults(func=cmd_catalog)
    sub.add_parser(
        "docs-audit", help="Verify zero personal paths and zero broken local Markdown links"
    ).set_defaults(func=cmd_docs_audit)

    sec = sub.add_parser("security", help="Run Bandit, pip check, and workflow security hygiene")
    sec.add_argument(
        "--pip-audit", action="store_true", help="Also execute pip-audit CVE vulnerability scan"
    )
    sec.set_defaults(func=cmd_security)

    stress = sub.add_parser("stress", help="Run stress/torture/gigantic batteries & benchmarks")
    stress.add_argument("--json-out", default="", help="Optional JSON output path for metrics")
    stress.set_defaults(func=cmd_stress)

    sub.add_parser(
        "refresh-catalog", help="Rebuild CATALOG.json, MANIFEST.json, SOURCES.md & vendor catalog"
    ).set_defaults(func=cmd_refresh_catalog)

    wiring = sub.add_parser("refresh-wiring", help="Regenerate wiring illustrations")
    wiring.add_argument(
        "--plates", action="store_true", help="Also render the 6 flagship HD CAD plates via Chrome"
    )
    wiring.set_defaults(func=cmd_refresh_wiring)

    scaf = sub.add_parser(
        "scaffold-range", help="Scaffold an Apollo-compliant <Manufacturer>/<Range>/ skeleton"
    )
    scaf.add_argument("--manufacturer", required=True, help="Canonical manufacturer folder name")
    scaf.add_argument("--range", required=True, help="Equipment range folder name")
    scaf.add_argument(
        "--category",
        required=True,
        choices=sorted(CATEGORY_METADATA.keys()),
        help="Equipment category prefix (INV, MET, BAT, SEN, COM, OTH)",
    )
    scaf.add_argument(
        "--output-root",
        default=str(REPO_ROOT / "production"),
        help="Target catalog root directory (default: production/)",
    )
    scaf.add_argument("--source-url", default="", help="Official vendor datasheet/manual URL")
    scaf.set_defaults(func=cmd_scaffold_range)

    bump = sub.add_parser("bump-version", help="Update SemVer in _version.py and pyproject.toml")
    bump.add_argument("version", help="Target SemVer version (e.g. 0.6.0)")
    bump.add_argument("--dry-run", action="store_true", help="Validate without modifying files")
    bump.set_defaults(func=cmd_bump_version)

    rel = sub.add_parser("release-check", help="Build wheel+sdist and verify packaging contracts")
    rel.add_argument(
        "--out-dir", default="", help="Optional directory to keep built wheel, sdist & SHA256SUMS"
    )
    rel.set_defaults(func=cmd_release_check)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return int(args.func(args))


if __name__ == "__main__":
    raise SystemExit(main())
