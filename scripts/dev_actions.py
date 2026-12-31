#!/usr/bin/env python3
"""Unified developer & CI action runner for DefFileGenerator.

Provides one consistent command interface for both local development and GitHub
Actions workflows so CI checks and local developer actions never diverge.

Usage:
    python scripts/dev_actions.py list
    python scripts/dev_actions.py quick
    python scripts/dev_actions.py full
    python scripts/dev_actions.py repo-hygiene [--staged]
    python scripts/dev_actions.py catalog
    python scripts/dev_actions.py docs-audit
    python scripts/dev_actions.py governance-audit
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
import ast
import hashlib
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import tarfile
import tempfile
import textwrap
import time
import tracemalloc
import unicodedata
import zipfile
from collections.abc import Callable, Iterator
from contextlib import contextmanager
from pathlib import Path
from stat import S_ISREG
from threading import Timer
from typing import Any
from urllib.parse import unquote

REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

SEMVER_RE = re.compile(r"^\d+\.\d+\.\d+(?:-(?:alpha|beta|rc)\.\d+)?$")
SAFE_SEGMENT_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$")
PERSONAL_PATH_RE = re.compile(
    r"file:///+[cC]:/Users/|C:\\\\Users\\\\[^\\\s]+|C:/Users/[^/\s]+|/Users/[^/\s]+|/home/[^/\s]+|G:(?:\\\\|/)My Drive|Path\.home\(\)\s*/\s*[\"']Downloads[\"']",
    re.IGNORECASE,
)
UNSAFE_GH_EXPR_RE = re.compile(
    r"\$\{\{\s*(?:github\.(?:event\.(?:issue|pull_request|comment|discussion)\.(?:title|body)|event\.inputs\.[^}]+|event\.commits[^}]+|event\.workflow_run\.head_branch|head_ref|ref(?:_name)?)|inputs\.[^}]+)\s*\}\}"
)
BLIND_GIT_ADD_RE = re.compile(r"(?m)(?:^|[;&|])\s*git\s+add\s+(?:-A|--all|\.)(?:\s|$)")
MD_LINK_RE = re.compile(r"!?\[[^\]]*\]\(([^)]+)\)")
HTML_LINK_RE = re.compile(r"""(?:href|src)=["']([^"']+)["']""", re.IGNORECASE)
GH_BLOB_URL_RE = re.compile(r"https://github\.com/Cylae/DefFileGenerator/blob/main/([^\s)\"'>#]+)")
FORBIDDEN_TRACKED_PREFIXES = (
    "definitions_history/",
    "docs/images/ranges/",
    "logs/",
    "scratch/",
    "dist/",
    "build/",
    ".worktrees/",
    "Definitions/",
    "generated_definitions/",
    "tagged_definitions/",
    "MarsRenewable_Definitions/",
    "FoxESS_P3_H3_Pro_Definitions/",
    "Dyness_DH_Series_Definitions/",
    "X7_Definitions/",
)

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
    ("full", "Run full 12-gate verification suite (verify_all.py --full)"),
    ("repo-hygiene", "Verify SSOT sources, size caps, zero tracked junk, and test hygiene"),
    ("catalog", "Verify 5-Pillar production catalog, deduplicated sources & manifest"),
    ("docs-audit", "Check 0 personal workstation paths and 0 broken local Markdown links"),
    (
        "governance-audit",
        "Verify Builder<->Challenger protocol, agent specs, backlog, ledger, spec & wheel SSOT",
    ),
    ("security", "Run Bandit security scan, pip check, and GitHub workflow security hygiene"),
    ("stress", "Run Generator & SemanticValidator throughput benchmarks + 5-Pillar catalog timing"),
    ("refresh-catalog", "Rebuild CATALOG.json, MANIFEST.json, SOURCES.md & verify production"),
    ("refresh-wiring", "Regenerate local per-range topology PNGs (and optional --plates HD atlas)"),
    (
        "regenerate-all",
        "Regenerate and verify 100% of CSV/INI definitions, pack ZIP, audit & 5-Pillar checks",
    ),
    ("scaffold-range", "Create an Apollo-compliant <Manufacturer>/<Range>/ skeleton"),
    ("bump-version", "Atomically synchronize package version across _version.py & pyproject.toml"),
    ("release-check", "Build wheel+sdist, run isolated clean-venv smoke test & SHA-256 report"),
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

CANONICAL_AGENT_IDS: tuple[str, ...] = (
    "archaeologist",
    "architect",
    "parser-pipeline",
    "modbus-validator",
    "cli-web-ux",
    "virtual-lab",
    "adversarial-qa",
    "remediation-debugger",
)
MANDATORY_AGENT_HEADINGS: tuple[str, ...] = (
    "## Scope & Owned Paths",
    "## Builder Deliverables",
    "## Paired Challenger & Attack Surface",
    "## Mandatory Challenge Rubric",
    "## Veto & Escalation Rules",
    "## Verification Commands",
)
AGENT_PY_REF_RE = re.compile(r"\b(?:DefFileGenerator|web|scripts)/[A-Za-z0-9_./-]+\.py\b")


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
    timeout: int = 3600,
) -> int:
    env = os.environ.copy()
    if clear_pythonpath:
        env.pop("PYTHONPATH", None)
    else:
        env["PYTHONPATH"] = str(REPO_ROOT)
    if extra_env:
        env.update(extra_env)
    print(f"\n==> {' '.join(cmd)}")
    proc = subprocess.run(cmd, cwd=str(cwd), env=env, check=False, timeout=timeout)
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

    hygiene_issues = audit_repo_hygiene(REPO_ROOT)
    if hygiene_issues:
        for issue in hygiene_issues[:25]:
            print(f"[HYGIENE] {issue}", file=sys.stderr)
        return 1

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
        f"| Tracked hygiene & size guardrails | **0 violations** | PASS |\n"
    )
    print("\n" + summary)
    _append_github_summary(summary)
    return 0


def _exists_case_exact(base: Path, target_rel: str) -> bool:
    """Verify target exists using exact segment casing even on case-insensitive Windows FS."""
    root = base.resolve()
    raw = target_rel.strip().rstrip("/")
    if not raw:
        return True
    cur = base
    for part in Path(raw).parts:
        if part in ("", "."):
            continue
        if part == "..":
            cur = cur.parent
            if not cur.is_dir():
                return False
            continue
        try:
            entries = os.listdir(cur)
        except OSError:
            return False
        if part not in entries:
            return False
        cur = cur / part
    resolved = cur.resolve()
    if resolved != root and root not in resolved.parents:
        return cur.exists()
    return cur.exists()


def audit_docs_and_paths(root: Path = REPO_ROOT) -> tuple[list[str], list[str]]:
    """Return (personal_path_hits, broken_local_md_links) across the repository."""
    skip_dirs = {
        ".git",
        ".venv",
        "node_modules",
        "__pycache__",
        ".pytest_cache",
        ".mypy_cache",
        ".ruff_cache",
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
        root / "README.fr.md",
        root / "AGENTS.md",
        root / "CLAUDE.md",
        root / "CHANGELOG.md",
        root / "CONTRIBUTING.md",
        root / "CONTRIBUTING.fr.md",
        root / "SECURITY.md",
        root / "ROADMAP.md",
        root / "scripts" / "README.md",
        root / "sources" / "README.md",
        root / "production" / "README.md",
        root / "production" / "SOURCES.md",
        root / "PROGRESS.md",
        root / ".autonomy" / "README.md",
        root / ".autonomy" / "CHALLENGE_PROTOCOL.md",
        root / ".autonomy" / "RESUME.md",
        *sorted((root / ".autonomy" / "agents").glob("*.md")),
        *sorted((root / "docs").rglob("*.md")),
        *sorted((root / ".agent" / "skills").glob("*/SKILL.md")),
    ]

    def _github_heading_anchors(markdown_text: str) -> set[str]:
        anchors: set[str] = set()
        counts: dict[str, int] = {}
        for line in markdown_text.splitlines():
            heading_match = re.match(r"^#{1,6}\s+(.*)$", line)
            if not heading_match:
                continue
            heading_text = re.sub(r"\s+#+$", "", heading_match.group(1)).strip()
            heading_text = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", heading_text)
            heading_text = re.sub(r"<[^>]+>", "", heading_text).replace("`", "")
            chars: list[str] = []
            for ch in heading_text.lower():
                cat = unicodedata.category(ch)
                if ch in " -_" or cat[0] in ("L", "N", "M"):
                    chars.append(ch)
            base = "".join(chars).replace(" ", "-")
            if base in counts:
                counts[base] += 1
                anchors.add(f"{base}-{counts[base]}")
            else:
                counts[base] = 0
                anchors.add(base)
        return anchors

    broken: list[str] = []
    for md in md_files:
        if not md.is_file():
            continue
        raw = md.read_text(encoding="utf-8", errors="ignore")
        # For CHANGELOG.md, limit strict local-link validation to the current [Unreleased] top section.
        if md.name == "CHANGELOG.md" and "## [0.5.0]" in raw:
            raw = raw.split("## [0.5.0]", 1)[0]
        stripped = re.sub(r"```.*?```", "", raw, flags=re.DOTALL)
        anchors = _github_heading_anchors(stripped)
        targets = [m.group(1).strip().split()[0] for m in MD_LINK_RE.finditer(stripped)]
        targets.extend(m.group(1).strip() for m in HTML_LINK_RE.finditer(stripped))
        for target in targets:
            if target.startswith(("http://", "https://", "mailto:", "file://", "data:")):
                continue
            if target.startswith("#"):
                frag = unquote(target[1:])
                if frag and frag not in anchors:
                    broken.append(f"{md.relative_to(root).as_posix()} -> {target}")
                continue
            path_part = unquote(target.split("#", 1)[0])
            if not path_part:
                continue
            if not _exists_case_exact(md.parent, path_part):
                broken.append(f"{md.relative_to(root).as_posix()} -> {target}")
        for blob_match in GH_BLOB_URL_RE.finditer(stripped):
            rel_repo = unquote(blob_match.group(1))
            if not _exists_case_exact(root, rel_repo):
                broken.append(f"{md.relative_to(root).as_posix()} -> {blob_match.group(0)}")

    for gh_file in sorted((root / ".github").rglob("*.yml")):
        rel_gh = gh_file.relative_to(root).as_posix()
        raw_gh = gh_file.read_text(encoding="utf-8", errors="ignore")
        for blob_match in GH_BLOB_URL_RE.finditer(raw_gh):
            rel_repo = unquote(blob_match.group(1))
            if not _exists_case_exact(root, rel_repo):
                broken.append(f"{rel_gh} -> {blob_match.group(0)}")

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


def _discover_python_modules(package_root: Path) -> set[str]:
    modules: set[str] = set()
    if not package_root.is_dir():
        return modules
    for dirpath, dirnames, filenames in os.walk(package_root):
        dirnames[:] = sorted(d for d in dirnames if d not in ("tests", "__pycache__"))
        rel_dir = Path(dirpath).relative_to(package_root.parent)
        for fname in sorted(filenames):
            if not fname.endswith(".py"):
                continue
            stem = fname[:-3]
            if stem == "__init__":
                modules.add(".".join(rel_dir.parts))
            else:
                modules.add(".".join((*rel_dir.parts, stem)))
    return modules


def _extract_ast_string_sequence(source_text: str, var_name: str, *, filename: str) -> set[str]:
    tree = ast.parse(source_text, filename=filename)
    for node in tree.body:
        if isinstance(node, ast.Assign):
            targets = node.targets
            value = node.value
        elif isinstance(node, ast.AnnAssign) and node.value is not None:
            targets = [node.target]
            value = node.value
        else:
            continue
        if any(isinstance(t, ast.Name) and t.id == var_name for t in targets) and isinstance(
            value, (ast.List, ast.Set, ast.Tuple)
        ):
            return {
                elt.value
                for elt in value.elts
                if isinstance(elt, ast.Constant) and isinstance(elt.value, str)
            }
    raise ValueError(f"{var_name} literal list/set not found in {filename}")


def audit_governance(root: Path = REPO_ROOT) -> list[str]:
    """Audit Builder<->Challenger protocol, agent specs, backlog, ledger, spec, and wheel SSOT."""
    issues: list[str] = []
    autonomy = root / ".autonomy"
    protocol_path = autonomy / "CHALLENGE_PROTOCOL.md"
    roles_path = autonomy / "agents" / "roles.md"
    for required_doc in (protocol_path, roles_path):
        if not required_doc.is_file():
            issues.append(
                f"Missing governance document: {required_doc.relative_to(root).as_posix()}"
            )

    agent_files: list[Path] = [p for p in (protocol_path, roles_path) if p.is_file()]
    for agent_id in CANONICAL_AGENT_IDS:
        spec_path = autonomy / "agents" / f"{agent_id}.md"
        if not spec_path.is_file():
            issues.append(f"Missing agent spec: {spec_path.relative_to(root).as_posix()}")
            continue
        agent_files.append(spec_path)
        spec_text = spec_path.read_text(encoding="utf-8", errors="ignore")
        for heading in MANDATORY_AGENT_HEADINGS:
            if heading not in spec_text:
                issues.append(
                    f"{spec_path.relative_to(root).as_posix()}: missing mandatory section {heading!r}"
                )

    for doc_path in agent_files:
        doc_text = doc_path.read_text(encoding="utf-8", errors="ignore")
        rel_doc = doc_path.relative_to(root).as_posix()
        for match in AGENT_PY_REF_RE.finditer(doc_text):
            rel_py = match.group(0)
            if not (root / rel_py).is_file():
                issues.append(f"{rel_doc}: references non-existent Python module {rel_py}")

    registry: frozenset[str] = frozenset(CANONICAL_AGENT_IDS)
    aliases: dict[str, str] = {}
    gk_path = autonomy / "gatekeeper_main.py"
    gk_module: Any = None
    if gk_path.is_file():
        spec = importlib.util.spec_from_file_location("dfg_governance_gk", gk_path)
        if spec and spec.loader:
            gk_module = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(gk_module)
            registry = frozenset(getattr(gk_module, "AGENT_REGISTRY", CANONICAL_AGENT_IDS))
            aliases = dict(getattr(gk_module, "LEGACY_AGENT_ALIASES", {}))
    else:
        issues.append("Missing .autonomy/gatekeeper_main.py")

    def _resolve(agent_id: object) -> str:
        if not isinstance(agent_id, str):
            return ""
        return aliases.get(agent_id, agent_id)

    backlog_path = autonomy / "backlog.json"
    if not backlog_path.is_file():
        issues.append("Missing .autonomy/backlog.json")
    else:
        try:
            tasks = json.loads(backlog_path.read_text(encoding="utf-8"))
        except Exception as exc:
            issues.append(f".autonomy/backlog.json: invalid JSON ({exc})")
            tasks = None
        if not isinstance(tasks, list) or not tasks:
            issues.append(".autonomy/backlog.json: must be a non-empty task list")
        else:
            if gk_module is not None:
                try:
                    gk_module.ordered(tasks)
                except Exception as exc:
                    issues.append(f".autonomy/backlog.json: DAG validation failed ({exc})")
            for task in tasks:
                tid = task.get("id", "<unknown>")
                owner = task.get("owner_agent")
                challenger = task.get("challenger_agent")
                if owner not in registry:
                    issues.append(
                        f".autonomy/backlog.json ({tid}): non-canonical owner_agent {owner!r}"
                    )
                if challenger not in registry:
                    issues.append(
                        f".autonomy/backlog.json ({tid}): missing or non-canonical challenger_agent {challenger!r}"
                    )
                elif _resolve(owner) == _resolve(challenger):
                    issues.append(
                        f".autonomy/backlog.json ({tid}): owner_agent == challenger_agent ({owner!r})"
                    )

    ledger_path = autonomy / "challenge_ledger.json"
    if not ledger_path.is_file():
        issues.append("Missing .autonomy/challenge_ledger.json")
    else:
        try:
            ledger = json.loads(ledger_path.read_text(encoding="utf-8"))
        except Exception as exc:
            issues.append(f".autonomy/challenge_ledger.json: invalid JSON ({exc})")
            ledger = None
        if (
            not isinstance(ledger, dict)
            or not isinstance(ledger.get("entries"), list)
            or not ledger["entries"]
        ):
            issues.append(
                ".autonomy/challenge_ledger.json: must contain a non-empty 'entries' list"
            )
        else:
            if gk_module is not None:
                issues.extend(gk_module.review_issues(ledger, certify=False))
            valid_statuses = ("OPEN", "IN_REVIEW", "CHALLENGED", "RESOLVED", "SIGNED_OFF")
            valid_verdicts = ("PENDING", "PASS", "VETO", "ESCALATED")
            for entry in ledger["entries"]:
                if not isinstance(entry, dict):
                    issues.append(".autonomy/challenge_ledger.json: entry must be an object")
                    continue
                eid = entry.get("id", "<unknown>")
                builder = entry.get("builder")
                challenger = entry.get("challenger")
                if (
                    not isinstance(builder, str)
                    or not isinstance(challenger, str)
                    or builder not in registry
                    or challenger not in registry
                ):
                    issues.append(
                        f".autonomy/challenge_ledger.json ({eid}): invalid builder={builder!r} or challenger={challenger!r}"
                    )
                elif _resolve(builder) == _resolve(challenger):
                    issues.append(
                        f".autonomy/challenge_ledger.json ({eid}): builder == challenger ({builder!r})"
                    )
                if entry.get("status") not in valid_statuses:
                    issues.append(
                        f".autonomy/challenge_ledger.json ({eid}): invalid status {entry.get('status')!r}"
                    )
                if entry.get("verdict") not in valid_verdicts:
                    issues.append(
                        f".autonomy/challenge_ledger.json ({eid}): invalid verdict {entry.get('verdict')!r}"
                    )

    spec_file = root / "DefFileGenerator.spec"
    if not spec_file.is_file():
        issues.append("Missing DefFileGenerator.spec")
    else:
        spec_text = spec_file.read_text(encoding="utf-8")
        try:
            spec_core = _extract_ast_string_sequence(
                spec_text, "collected_hiddenimports", filename=str(spec_file)
            )
            missing_core = sorted(_discover_python_modules(root / "DefFileGenerator") - spec_core)
            if missing_core:
                issues.append(
                    f"DefFileGenerator.spec collected_hiddenimports missing modules: {missing_core}"
                )
        except ValueError as exc:
            issues.append(str(exc))
        try:
            spec_web = _extract_ast_string_sequence(
                spec_text, "CLI_WEB_HIDDENIMPORTS", filename=str(spec_file)
            )
            missing_web = sorted(_discover_python_modules(root / "web") - spec_web)
            if missing_web:
                issues.append(
                    f"DefFileGenerator.spec CLI_WEB_HIDDENIMPORTS missing modules: {missing_web}"
                )
        except ValueError as exc:
            issues.append(str(exc))

    dev_actions_path = root / "scripts" / "dev_actions.py"
    verify_all_path = (
        root / ".agent" / "skills" / "verification-and-e2e" / "scripts" / "verify_all.py"
    )
    ci_path = root / ".github" / "workflows" / "ci.yml"
    wheel_sets: dict[str, set[str]] = {}
    for label, fpath, var_name in (
        ("scripts/dev_actions.py", dev_actions_path, "REQUIRED_WHEEL_FILES"),
        ("verify_all.py", verify_all_path, "REQUIRED_WHEEL_FILES"),
    ):
        if not fpath.is_file():
            issues.append(f"Missing wheel SSOT file: {label}")
            continue
        try:
            wheel_sets[label] = _extract_ast_string_sequence(
                fpath.read_text(encoding="utf-8"), var_name, filename=label
            )
        except ValueError as exc:
            issues.append(str(exc))

    if not ci_path.is_file():
        issues.append("Missing .github/workflows/ci.yml")
    else:
        ci_text = ci_path.read_text(encoding="utf-8")
        ci_match = re.search(r"(?m)^\s*(required\s*=\s*\{.*?\})", ci_text, flags=re.DOTALL)
        if not ci_match:
            issues.append(".github/workflows/ci.yml: missing required = {...} wheel set")
        else:
            try:
                wheel_sets["ci.yml"] = _extract_ast_string_sequence(
                    textwrap.dedent(ci_match.group(1)), "required", filename="ci.yml"
                )
            except (ValueError, SyntaxError) as exc:
                issues.append(f".github/workflows/ci.yml: unable to parse wheel set ({exc})")

    if len(wheel_sets) == 3:
        baseline = wheel_sets["scripts/dev_actions.py"]
        for label, other in wheel_sets.items():
            if other != baseline:
                issues.append(
                    f"Wheel REQUIRED_WHEEL_FILES drift in {label}: "
                    f"missing={sorted(baseline - other)}, extra={sorted(other - baseline)}"
                )
        mandatory_wheel_entries = {
            "web/app.py",
            "web/middleware.py",
            "web/schemas.py",
            "web/sunspec.py",
            "web/versions_discovery.py",
            "web/wiring_bundle.py",
            "DefFileGenerator/vendors/_base.py",
            "DefFileGenerator/virtual_lab/fault_injection.py",
            "DefFileGenerator/virtual_lab/live_prober.py",
            "DefFileGenerator/virtual_lab/modbus_sim.py",
            "DefFileGenerator/wiring_illustrations.py",
        }
        web_dir = root / "web"
        if web_dir.is_dir():
            mandatory_wheel_entries.update(
                py_file.relative_to(root).as_posix()
                for py_file in sorted(web_dir.rglob("*.py"))
                if "__pycache__" not in py_file.parts
            )
        missing_mandatory = sorted(mandatory_wheel_entries - baseline)
        if missing_mandatory:
            issues.append(
                f"REQUIRED_WHEEL_FILES missing critical runtime modules: {missing_mandatory}"
            )

    return issues


def cmd_governance_audit(_args: argparse.Namespace) -> int:
    issues = audit_governance(REPO_ROOT)
    print(f"GOVERNANCE_ISSUES={len(issues)}")
    for item in issues[:25]:
        print(f"  [GOVERNANCE] {item}", file=sys.stderr)
    _append_github_summary(
        "### Builder <-> Challenger Governance & Packaging Audit\n\n"
        f"- Governance / SSOT parity violations: **{len(issues)}**\n"
    )
    return 0 if not issues else 1


def audit_github_workflows(root: Path = REPO_ROOT) -> list[str]:
    """Validate syntax, least-privilege permissions, and injection hygiene in .github/workflows."""
    workflows = {
        path.relative_to(root).as_posix(): path.read_text(encoding="utf-8")
        for path in sorted((root / ".github" / "workflows").glob("*"))
        if path.is_file() and path.suffix in {".yml", ".yaml"}
    }
    return _audit_github_workflow_contents(workflows)


def _audit_github_workflow_contents(workflows: dict[str, str]) -> list[str]:
    import yaml

    issues: list[str] = []
    if not workflows:
        return ["Missing repository GitHub workflows"]

    for rel, raw in workflows.items():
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
                if isinstance(run_block, str) and BLIND_GIT_ADD_RE.search(run_block):
                    issues.append(
                        f"{rel} ({job_name} step #{step_idx}): blind 'git add -A/.' forbidden; stage explicit paths."
                    )
    return issues


_FROZEN_LEGACY_WAVE_TESTS: frozenset[str] = frozenset(
    {
        "test_audit_wave2_regressions.py",
        "test_coverage_wave2.py",
        "test_coverage_wave6.py",
        "test_coverage_wave7.py",
        "test_coverage_wave13.py",
        "test_coverage_wave15.py",
        "test_coverage_wave16.py",
        "test_coverage_wave17.py",
        "test_coverage_wave18.py",
        "test_coverage_wave19.py",
        "test_coverage_wave20.py",
        "test_coverage_wave21.py",
        "test_coverage_wave22.py",
        "test_coverage_wave23.py",
        "test_coverage_wave24.py",
        "test_coverage_wave25.py",
        "test_coverage_wave26.py",
        "test_coverage_wave27.py",
        "test_coverage_wave28.py",
        "test_coverage_wave29_massive_reporting_and_validation.py",
        "test_coverage_wave30_mastery.py",
        "test_coverage_wave31_cli_and_reports.py",
        "test_mission_audit_contracts.py",
        "test_mission_v9_regressions.py",
        "test_wave8_hardening.py",
        "test_wave9_hardening.py",
        "test_wave10_hardening.py",
        "test_wave11_hardening.py",
        "test_wave12_hardening.py",
        "test_wave14_hardening.py",
    }
)
_LEGACY_WAVE_RE = re.compile(
    r"^test_(?:coverage_wave\d+.*|wave\d+_hardening|mission_.*|audit_wave\d+.*)\.py$"
)
_FORBIDDEN_TEST_BINARY_EXTS: frozenset[str] = frozenset(
    {
        ".pdf",
        ".xlsx",
        ".xls",
        ".xlsm",
        ".zip",
        ".7z",
        ".tar",
        ".gz",
        ".png",
        ".jpg",
        ".jpeg",
        ".gif",
        ".webp",
        ".mp4",
        ".exe",
        ".dll",
    }
)
_FORBIDDEN_TRACKED_PARTS: frozenset[str] = frozenset(
    {
        "__pycache__",
        ".pytest_cache",
        ".mypy_cache",
        ".ruff_cache",
        "scratch",
        ".vscode",
        ".idea",
        "definitions_history",
        "build",
        "dist",
        ".worktrees",
        "htmlcov",
        "node_modules",
        "generated_definitions",
        "tagged_definitions",
        "stress_test_data",
    }
)
_FORBIDDEN_TRACKED_NAMES: frozenset[str] = frozenset(
    {"Thumbs.db", ".DS_Store", "desktop.ini", "dup_report.json"}
)
_FORBIDDEN_TRACKED_EXTS: frozenset[str] = frozenset(
    {".pyc", ".pyo", ".pyd", ".log", ".tmp", ".bak", ".orig", ".swp", ".exe", ".whl"}
)
_TEXT_SOURCE_EXTS: frozenset[str] = frozenset(
    {".xml", ".csv", ".txt", ".json", ".html", ".htm", ".md", ".tsv", ".ini"}
)
_LARGE_FILE_ALLOWLIST: frozenset[str] = frozenset(
    {"DefFileGenerator/dataset_knowledge.json", "production/CATALOG.json"}
)
_TEST_REF_IN_TEXT_RE = re.compile(r"\b(tests/test_[A-Za-z0-9_]+\.py)\b")
_TEST_DEF_RE = re.compile(r"^\s*(?:async\s+def\s+test_|def\s+test_|class\s+Test\w*)", re.MULTILINE)
_SOURCE_INDEX_PATHS = {"sources/MANIFEST.json", "sources/README.md"}
_FILE_SIZE_CAP = 25 * 1024 * 1024


def _is_source_index_path(rel: str) -> bool:
    if rel in _SOURCE_INDEX_PATHS:
        return True
    parts = Path(rel).parts
    return len(parts) == 3 and parts[0] == "sources" and parts[2] == "README_DOC.md"


def _git_output(root: Path, *args: str, input_bytes: bytes | None = None) -> bytes:
    return subprocess.run(
        ["git", *args],
        cwd=root,
        input=input_bytes,
        capture_output=True,
        check=True,
        timeout=30,
    ).stdout


def _git_index(root: Path) -> dict[str, bytes]:
    indexed_root = _git_output(root, "rev-parse", "--show-toplevel").decode("utf-8").strip()
    if Path(indexed_root).resolve() != root:
        raise ValueError("Git resolved a different repository root")

    entries: dict[str, bytes] = {}
    for row in _git_output(root, "ls-files", "--stage", "-z").split(b"\0"):
        if not row:
            continue
        metadata, raw_path = row.split(b"\t", 1)
        mode, object_id, stage = metadata.split()
        relative = raw_path.decode("utf-8")
        if stage != b"0":
            raise ValueError(f"Unmerged index path: {relative}")
        if mode not in {b"100644", b"100755"}:
            raise ValueError(f"Indexed path is not a regular file: {relative}")
        path = Path(relative)
        if path.drive or path.is_absolute() or ".." in path.parts:
            raise ValueError(f"Invalid index path: {relative}")
        entries[relative] = object_id
    return entries


def _intent_to_add_paths(root: Path) -> set[str]:
    args = ("diff", "--cached", "--name-only", "--diff-filter=A", "--no-renames", "-z")
    visible = _git_output(root, *args, "--ita-visible-in-index").decode("utf-8").split("\0")
    invisible = _git_output(root, *args, "--ita-invisible-in-index").decode("utf-8").split("\0")
    return set(visible).difference(invisible)


def _git_blob_sizes(root: Path, object_ids: list[bytes]) -> dict[bytes, int]:
    input_bytes = b"".join(oid + b"\n" for oid in object_ids)
    sizes: dict[bytes, int] = {}
    for expected, line in zip(
        object_ids,
        _git_output(root, "cat-file", "--batch-check", input_bytes=input_bytes).splitlines(),
        strict=True,
    ):
        oid, kind, size = line.split()
        if oid != expected or kind != b"blob":
            raise ValueError("Unexpected object in Git index")
        sizes[oid] = int(size)
    return sizes


@contextmanager
def _git_blob_reader(
    root: Path, entries: dict[str, bytes]
) -> Iterator[Callable[[str, int], bytes]]:
    # One process streams indexed bytes without checking files out or buffering the entire archive.
    with subprocess.Popen(
        ["git", "cat-file", "--batch"],
        cwd=root,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.DEVNULL,
    ) as process:
        assert process.stdin is not None and process.stdout is not None
        writer, reader = process.stdin, process.stdout
        timeout = Timer(180, process.kill)
        timeout.daemon = True
        timeout.start()

        def read(rel: str, size: int) -> bytes:
            oid = entries[rel]
            writer.write(oid + b"\n")
            writer.flush()
            if reader.readline(128) != oid + b" blob " + str(size).encode("ascii") + b"\n":
                raise ValueError(f"Unable to read indexed blob: {rel}")
            raw = reader.read(size)
            if len(raw) != size or reader.read(1) != b"\n":
                raise ValueError(f"Truncated indexed blob: {rel}")
            return raw

        try:
            yield read
            writer.close()
            if process.wait(timeout=5):
                raise ValueError("Git blob stream failed")
        finally:
            timeout.cancel()
            if process.poll() is None:
                process.kill()


def _repository_ignored_paths(root: Path, rules: dict[str, bytes]) -> list[str]:
    if not rules:
        return []

    # Only the selected repository's ignore rules participate. Git handles path scoping,
    # nesting, and negation in a temporary worktree that contains the ignore files alone.
    with tempfile.TemporaryDirectory(prefix="dfg_gitignore_") as tmp_dir:
        for path, data in rules.items():
            destination = Path(tmp_dir) / path
            destination.parent.mkdir(parents=True, exist_ok=True)
            destination.write_bytes(data)
        result = _git_output(
            root,
            f"--work-tree={tmp_dir}",
            "ls-files",
            "-ci",
            "--exclude-per-directory=.gitignore",
            "-z",
        )
    return [rel for rel in result.decode("utf-8").split("\0") if rel]


def _walk_repo_files(root: Path) -> list[str]:
    walked = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted(d for d in dirnames if d not in {".git", ".venv", "node_modules"})
        for fname in sorted(filenames):
            walked.append((Path(dirpath) / fname).relative_to(root).as_posix())
    return walked


def _audit_repo_files(
    root: Path,
    tracked: list[str],
    file_size: Callable[[str], int],
    read_bytes: Callable[[str, int], bytes],
    *,
    git_checkout: bool,
) -> list[str]:
    issues: list[str] = []
    source_shas: dict[str, str] = {}
    source_eol_shas: dict[str, str] = {}
    source_sizes: set[int] = set()
    source_text_sizes: set[tuple[int, int]] = set()
    fixture_shas: dict[str, str] = {}
    ignore_rules: dict[str, bytes] = {}
    workflows: dict[str, str] = {}
    tracked_set = set(tracked)

    # Process the source archive first so every other file can be compared with it.
    for rel in sorted(tracked, key=lambda path: (not path.startswith("sources/"), path)):
        path = Path(rel)
        parts = path.parts
        name = path.name
        suffix = path.suffix.lower()
        in_sources = rel.startswith("sources/")
        is_source = in_sources and not _is_source_index_path(rel)
        in_tests = rel.startswith("tests/")
        is_test = in_tests and name.startswith("test_") and suffix == ".py"
        is_fixture = rel.startswith("tests/fixtures/")
        is_workflow = parts[:-1] == (".github", "workflows") and suffix in {".yml", ".yaml"}
        has_test_references = (
            is_workflow
            or (parts[:-1] == ("scripts",) and suffix == ".py")
            or (parts[0] == ".agent" and suffix in {".yml", ".yaml", ".py", ".md"})
        )

        if name.startswith(("~$", ".~lock.")):
            issues.append(f"Office lockfile must never be tracked: {rel}")
        if rel.startswith(FORBIDDEN_TRACKED_PREFIXES) or any(
            p in _FORBIDDEN_TRACKED_PARTS or p.endswith(".egg-info") for p in parts
        ):
            issues.append(f"Forbidden build/cache/history path tracked: {rel}")
        if (
            name in _FORBIDDEN_TRACKED_NAMES
            or suffix in _FORBIDDEN_TRACKED_EXTS
            or rel.lower().endswith(".tar.gz")
        ):
            issues.append(f"Forbidden temporary/binary/OS junk tracked: {rel}")
        if not in_sources and any(part.casefold() == "sources" for part in parts[:-1]):
            issues.append(f"Manufacturer sources belong under sources/<Manufacturer>/: {rel}")
        if rel.startswith("production/") and len(parts) >= 3 and parts[2].startswith("Legacy_"):
            issues.append(
                f"Legacy_* ranges are disallowed under production/; keep only canonical ranges: {rel}"
            )

        size = file_size(rel)
        if size > _FILE_SIZE_CAP:
            issues.append(f"File exceeds 25 MiB hard size cap ({size} B): {rel}")
            continue

        if in_tests:
            if size > 100 * 1024:
                if is_fixture:
                    issues.append(f"Oversized test fixture ({size} B > 100 KiB): {rel}")
                issues.append(f"Test asset exceeds 100 KiB limit ({size} B): {rel}")
                continue
            if suffix in _FORBIDDEN_TEST_BINARY_EXTS:
                issues.append(f"Binary fixture not allowed under tests/: {rel}")
        elif rel.startswith("production/") and suffix in {".csv", ".ini"}:
            if size > 2 * 1024 * 1024:
                issues.append(f"Production definition exceeds 2 MiB limit ({size} B): {rel}")
                continue
        elif not in_sources and not (rel.startswith("docs/images/") and suffix == ".png"):
            if rel not in _LARGE_FILE_ALLOWLIST and size > 512 * 1024:
                issues.append(f"Tracked file exceeds 512 KiB limit ({size} B): {rel}")
                continue

        # A text copy can add at most one CR byte for each normalized newline.
        matches_text_size = any(low <= size <= high for low, high in source_text_sizes)
        if not (
            is_source
            or is_fixture
            or is_test
            or has_test_references
            or name == ".gitignore"
            or size in source_sizes
            or matches_text_size
        ):
            continue
        raw = read_bytes(rel, size)
        sha = hashlib.sha256(raw).hexdigest()

        if is_source:
            source_sizes.add(size)
            if sha in source_shas:
                issues.append(f"Duplicate SHA-256 in sources/: {rel} == {source_shas[sha]}")
            else:
                source_shas[sha] = rel
            if suffix in _TEXT_SOURCE_EXTS:
                normalized = raw.replace(b"\r\n", b"\n")
                norm_size = len(normalized)
                source_text_sizes.add((norm_size, norm_size + normalized.count(b"\n")))
                eol_sha = hashlib.sha256(normalized).hexdigest()
                if eol_sha in source_eol_shas:
                    issues.append(
                        f"EOL-only duplicate text source in sources/: {rel} == {source_eol_shas[eol_sha]}"
                    )
                else:
                    source_eol_shas[eol_sha] = rel
        elif not in_sources:
            exact = source_shas.get(sha)
            if exact:
                issues.append(f"Duplicate of archived source: {rel} == {exact}")
            elif matches_text_size:
                eol_sha = hashlib.sha256(raw.replace(b"\r\n", b"\n")).hexdigest()
                normalized_source = source_eol_shas.get(eol_sha)
                if normalized_source:
                    issues.append(
                        f"EOL-only duplicate of archived source: {rel} == {normalized_source}"
                    )

        if is_fixture:
            if sha in fixture_shas:
                issues.append(f"Duplicate test fixture SHA-256: {rel} == {fixture_shas[sha]}")
            else:
                fixture_shas[sha] = rel

        if is_test:
            if not _TEST_DEF_RE.search(raw.decode("utf-8", errors="ignore")):
                issues.append(f"Zero-test file in tests/ (move or remove): {rel}")
            if _LEGACY_WAVE_RE.match(name) and name not in _FROZEN_LEGACY_WAVE_TESTS:
                issues.append(
                    f"New ad-hoc wave/mission test file disallowed; add to domain suite: {rel}"
                )

        if name == ".gitignore":
            ignore_rules[rel] = raw
        if is_workflow:
            workflows[rel] = raw.decode("utf-8")
        if has_test_references:
            for match in _TEST_REF_IN_TEXT_RE.finditer(raw.decode("utf-8", errors="ignore")):
                target = match.group(1)
                if target != "tests/test_runner.py" and target not in tracked_set:
                    issues.append(f"Missing referenced test {target} cited in {rel}")

    if git_checkout:
        issues.extend(
            f"Tracked file matches .gitignore (run 'git rm --cached'): {rel}"
            for rel in _repository_ignored_paths(root, ignore_rules)
            if rel in tracked_set
        )
    issues.extend(_audit_github_workflow_contents(workflows))
    return issues


def audit_repo_hygiene(root: Path = REPO_ROOT, *, staged: bool = False) -> list[str]:
    """Audit tracked files using working-tree bytes or the Git index snapshot."""
    root = root.resolve()

    def working_size(rel: str) -> int:
        path = root / rel
        if not path.parent.resolve().is_relative_to(root):
            raise ValueError(f"Working-tree path is not a regular file within the checkout: {rel}")
        status = path.lstat()
        if not S_ISREG(status.st_mode):
            raise ValueError(f"Working-tree path is not a regular file: {rel}")
        return status.st_size

    def working_bytes(rel: str, size: int) -> bytes:
        with (root / rel).open("rb") as handle:
            raw = handle.read(size + 1)
        if len(raw) != size:
            raise ValueError(f"Working-tree file size changed during the audit: {rel}")
        return raw

    try:
        git_checkout = os.path.lexists(root / ".git")
        if staged and not git_checkout:
            raise ValueError("A Git checkout is required to audit staged files")
        entries = _git_index(root) if git_checkout else {}
        if staged:
            for rel in _intent_to_add_paths(root):
                entries.pop(rel, None)
            sizes = _git_blob_sizes(root, list(dict.fromkeys(entries.values())))
            with _git_blob_reader(root, entries) as reader:
                return _audit_repo_files(
                    root, list(entries), lambda rel: sizes[entries[rel]], reader, git_checkout=True
                )
        tracked = list(entries) if git_checkout else _walk_repo_files(root)
        return _audit_repo_files(
            root, tracked, working_size, working_bytes, git_checkout=git_checkout
        )
    except (OSError, ValueError, subprocess.SubprocessError) as exc:
        return [f"Unable to audit repository files: {exc}"]


def cmd_repo_hygiene(args: argparse.Namespace) -> int:
    issues = audit_repo_hygiene(REPO_ROOT, staged=args.staged)
    print(f"REPO_HYGIENE_ISSUES={len(issues)}")
    for item in issues:
        print(f"  [HYGIENE] {item}", file=sys.stderr)
    return 0 if not issues else 1


SECRET_SCAN_PATTERNS: tuple[tuple[str, re.Pattern[str]], ...] = (
    ("private_key", re.compile(r"-----BEGIN (?:RSA |EC |DSA |OPENSSH )?PRIVATE KEY-----")),
    ("github_token", re.compile(r"\b(?:ghp|gho|ghu|ghs|ghr)_[A-Za-z0-9]{36,}\b")),
    ("aws_access_key", re.compile(r"\bAKIA[0-9A-Z]{16}\b")),
    ("url_credentials", re.compile(r"https?://[^/\s:@]+:[^/\s:@]+@[^/\s]+")),
)


def audit_secrets(root: Path = REPO_ROOT) -> list[str]:
    """Scan tracked text files for accidental secrets, private keys, or credentialed URLs."""
    issues: list[str] = []
    try:
        tracked = _git_output(root, "ls-files", "-z").decode("utf-8", "replace").split("\0")
    except (OSError, subprocess.SubprocessError):
        tracked = _walk_repo_files(root)

    skip_exts = {".pdf", ".png", ".jpg", ".jpeg", ".gif", ".ico", ".xlsx", ".xlsm", ".xls", ".zip"}
    for rel in tracked:
        if not rel or rel == "scripts/dev_actions.py":
            continue
        p = root / rel
        if not p.is_file() or p.suffix.lower() in skip_exts or p.stat().st_size > 2 * 1024 * 1024:
            continue
        text = p.read_text(encoding="utf-8", errors="ignore")
        for label, pattern in SECRET_SCAN_PATTERNS:
            if pattern.search(text):
                issues.append(f"Potential secret ({label}) detected in {rel}")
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

    hygiene_issues = audit_repo_hygiene(REPO_ROOT)
    if hygiene_issues:
        for issue in hygiene_issues[:25]:
            print(f"[REPO-HYGIENE] {issue}", file=sys.stderr)
        return 1
    print("[REPO-HYGIENE] Zero forbidden tracked files, lock files, or oversized fixtures.")

    secret_issues = audit_secrets(REPO_ROOT)
    if secret_issues:
        for issue in secret_issues[:25]:
            print(f"[SECRETS] {issue}", file=sys.stderr)
        return 1
    print("[SECRETS] Zero secrets, private keys, or credentialed URLs detected.")

    if args.pip_audit:
        audit_cmd = _resolve_tool("pip-audit")
        if audit_cmd is None:
            print(
                "[ERROR] --pip-audit was requested, but pip-audit is not installed.",
                file=sys.stderr,
            )
            return 1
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
    from DefFileGenerator.io_utils import staged_text_output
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
        with staged_text_output(out_path, encoding="utf-8") as handle:
            handle.write(json.dumps(metrics, indent=2) + "\n")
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
        [sys.executable, "scripts/generate_definitions_catalog.py", "--production"],
        [sys.executable, "scripts/import_and_organize_sources.py", "--index-only"],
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


def cmd_regenerate_all(args: argparse.Namespace) -> int:
    """Regenerate (or verify with --check) 100% of catalog CSVs, INIs, pack ZIP, and 5-Pillar gates."""
    steps: list[list[str]] = []
    if getattr(args, "check", False):
        steps.append([sys.executable, "scripts/regenerate_all_definitions.py", "--check"])
    else:
        steps.extend(
            [
                [sys.executable, "scripts/regenerate_all_definitions.py"],
                [sys.executable, "-m", "DefFileGenerator.main", "catalog", "regenerate-ini"],
                [sys.executable, "scripts/dev_actions.py", "refresh-catalog"],
                [sys.executable, "scripts/dev_actions.py", "refresh-wiring"],
            ]
        )
    steps.extend(
        [
            [sys.executable, "-m", "DefFileGenerator.main", "catalog", "verify", "--json"],
            [
                sys.executable,
                "-m",
                "DefFileGenerator.main",
                "catalog",
                "verify",
                "--path",
                "catalog",
                "--json",
            ],
            [
                sys.executable,
                "-m",
                "DefFileGenerator.main",
                "catalog",
                "regenerate-ini",
                "--check",
                "--json",
            ],
            [
                sys.executable,
                "-m",
                "DefFileGenerator.main",
                "catalog",
                "regenerate-ini",
                "--path",
                "catalog",
                "--check",
                "--json",
            ],
            [
                sys.executable,
                "-m",
                "DefFileGenerator.main",
                "catalog",
                "check-sources",
                "--sources",
                "sources",
                "--path",
                "production",
            ],
            [sys.executable, "scripts/rebuild_definitions.py"],
            [sys.executable, "scripts/audit_rebuild.py"],
            [sys.executable, "scripts/validate_production.py"],
        ]
    )
    for cmd in steps:
        rc = _run(cmd)
        if rc != 0:
            return rc
    return 0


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
        from DefFileGenerator.io_utils import staged_bytes_output

        with staged_bytes_output(csv_path) as bf:
            bf.write(("\r\n".join(csv_lines) + "\r\n").encode("utf-8"))

    from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

    ini_path = sun_dir / f"{stem}.ini"
    if not ini_path.exists():
        ini_ok, ini_issues = convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path)
        if not ini_ok:
            raise RuntimeError(f"Failed generating companion INI: {ini_issues}")

    if source_url:
        notes_path = range_dir / "NOTES.md"
        if not notes_path.exists():
            from DefFileGenerator.io_utils import staged_text_output

            with staged_text_output(notes_path, encoding="utf-8") as nf:
                nf.write(
                    f"# {manufacturer} {range_name} — Source Reference\n\n"
                    f"- **Official Reference**: {source_url}\n"
                    f"- Place downloaded source files in `sources/{manufacturer}/`.\n"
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
        from DefFileGenerator.io_utils import staged_text_output

        for target, content in ((ver_file, new_ver_text), (pyproject_file, new_py_text)):
            with staged_text_output(target, encoding="utf-8") as tf:
                tf.write(content)
        if (root / "uv.lock").is_file():
            uv_cmd = _resolve_tool("uv")
            if uv_cmd is not None:
                rc_uv = _run([*uv_cmd, "lock", "--offline"], cwd=root)
                if rc_uv != 0:
                    raise RuntimeError(f"uv lock --offline failed with exit code {rc_uv}")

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
        if out_dir == REPO_ROOT.resolve():
            print("[ERROR] Refusing to use repository root as --out-dir.", file=sys.stderr)
            return 2
        out_dir.mkdir(parents=True, exist_ok=True)
        for pattern in ("*.whl", "*.tar.gz", "SHA256SUMS.txt"):
            for existing in out_dir.glob(pattern):
                if existing.is_file():
                    existing.unlink()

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
            if hasattr(tarfile, "data_filter"):
                tf.extractall(sdist_extract_dir, filter="data")
            else:
                extract_root = sdist_extract_dir.resolve()
                safe_members: list[tarfile.TarInfo] = []
                for member in tf.getmembers():
                    if member.issym() or member.islnk() or member.isdev():
                        print(
                            f"[FAIL] Unsafe archive link/device entry: {member.name}",
                            file=sys.stderr,
                        )
                        return 1
                    member_path = Path(member.name)
                    if member_path.is_absolute() or ".." in member_path.parts:
                        print(f"[FAIL] Unsafe archive path: {member.name}", file=sys.stderr)
                        return 1
                    dest = (extract_root / member_path).resolve()
                    if not dest.is_relative_to(extract_root):
                        print(f"[FAIL] Archive path escape: {member.name}", file=sys.stderr)
                        return 1
                    safe_members.append(member)
                tf.extractall(sdist_extract_dir, members=safe_members)  # nosec B202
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

        with zipfile.ZipFile(wheels[0]) as zf:
            names = set(zf.namelist())
            missing = sorted(REQUIRED_WHEEL_FILES - names)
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
        from DefFileGenerator.io_utils import staged_text_output

        sums_file = out_dir / "SHA256SUMS.txt"
        with staged_text_output(sums_file, encoding="utf-8") as sf:
            sf.write("\n".join(sums) + "\n")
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
    hygiene = sub.add_parser(
        "repo-hygiene", help="Verify SSOT sources, size caps, zero tracked junk, and test hygiene"
    )
    hygiene.add_argument("--staged", action="store_true", help="Audit the Git index snapshot")
    hygiene.set_defaults(func=cmd_repo_hygiene)
    sub.add_parser(
        "catalog", help="Verify production catalog, deduplicated sources, manifest & repo hygiene"
    ).set_defaults(func=cmd_catalog)
    sub.add_parser(
        "docs-audit", help="Verify zero personal paths and zero broken local/HTML/GitHub links"
    ).set_defaults(func=cmd_docs_audit)
    sub.add_parser(
        "governance-audit",
        help="Verify Builder<->Challenger protocol, agent specs, backlog, ledger, spec & wheel SSOT",
    ).set_defaults(func=cmd_governance_audit)

    sec = sub.add_parser("security", help="Run Bandit, pip check, and workflow security hygiene")
    sec.add_argument(
        "--pip-audit", action="store_true", help="Also execute pip-audit CVE vulnerability scan"
    )
    sec.set_defaults(func=cmd_security)

    stress = sub.add_parser("stress", help="Run stress generator benchmarks & catalog timings")
    stress.add_argument("--json-out", default="", help="Optional JSON output path for metrics")
    stress.set_defaults(func=cmd_stress)

    sub.add_parser(
        "refresh-catalog",
        help="Rebuild CATALOG.json, MANIFEST.json, SOURCES.md & production README",
    ).set_defaults(func=cmd_refresh_catalog)

    wiring = sub.add_parser(
        "refresh-wiring", help="Regenerate local per-range wiring illustrations"
    )
    wiring.add_argument(
        "--plates", action="store_true", help="Also render the 6 flagship HD CAD plates via Chrome"
    )
    wiring.set_defaults(func=cmd_refresh_wiring)

    regen = sub.add_parser(
        "regenerate-all",
        help="Regenerate and verify 100% of CSV/INI definitions, pack ZIP, audit & 5-Pillar checks",
    )
    regen.add_argument(
        "--check",
        action="store_true",
        help="Verify-only mode without mutating companion INIs, catalogs, or wiring files",
    )
    regen.set_defaults(func=cmd_regenerate_all)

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
