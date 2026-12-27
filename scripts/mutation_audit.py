#!/usr/bin/env python3
"""Cross-platform AST mutation testing harness for DefFileGenerator core validators.

Copies the target module into an isolated temporary package copy, mutates
boundary/comparison/boolean operators in critical validation functions, and
runs targeted pytest suites to measure mutant kill rate without touching the
repository working tree.
"""

from __future__ import annotations

import argparse
import ast
import copy
import os
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]

TARGET_FUNCTIONS: dict[str, set[str]] = {
    "DefFileGenerator/core/types_and_addresses.py": {
        "validate_type",
        "validate_address",
        "get_register_count",
    },
    "DefFileGenerator/core/protocol_intel.py": {
        "resolve_modicon_address",
        "parse_scaling_expression",
    },
    "DefFileGenerator/core/validator.py": {
        "validate_row_tag",
        "_detect_csv_encoding",
    },
    "DefFileGenerator/production_governor.py": {
        "verify_file_pillars",
    },
}

DEFAULT_TEST_SUITES = [
    "tests/test_def_gen.py",
    "tests/test_def_gen_edge.py",
    "tests/test_address_edge.py",
    "tests/test_5pillars_strict_certification.py",
    "tests/test_property_modbus.py",
]


@dataclass(frozen=True)
class Mutant:
    rel_file: str
    function: str
    line: int
    description: str
    source: str


def _collect_mutants(rel_file: str, target_funcs: set[str]) -> list[Mutant]:
    src_path = REPO_ROOT / rel_file
    original = src_path.read_text(encoding="utf-8")
    tree = ast.parse(original, filename=rel_file)
    mutants: list[Mutant] = []

    class _Finder(ast.NodeVisitor):
        def __init__(self) -> None:
            self.current_func: str | None = None

        def visit_FunctionDef(self, node: ast.FunctionDef) -> None:
            prev = self.current_func
            if node.name in target_funcs:
                self.current_func = node.name
            self.generic_visit(node)
            self.current_func = prev

        def visit_Compare(self, node: ast.Compare) -> None:
            if self.current_func and len(node.ops) == 1:
                op = node.ops[0]
                swap: type[ast.cmpop] | None = None
                if isinstance(op, ast.Lt):
                    swap = ast.LtE
                elif isinstance(op, ast.LtE):
                    swap = ast.Lt
                elif isinstance(op, ast.Gt):
                    swap = ast.GtE
                elif isinstance(op, ast.GtE):
                    swap = ast.Gt
                elif isinstance(op, ast.Eq):
                    swap = ast.NotEq
                elif isinstance(op, ast.NotEq):
                    swap = ast.Eq
                if swap is not None:
                    old_op = node.ops[0]
                    node.ops[0] = swap()
                    mutated = ast.unparse(tree)
                    node.ops[0] = old_op
                    mutants.append(
                        Mutant(
                            rel_file=rel_file,
                            function=self.current_func,
                            line=node.lineno,
                            description=f"Compare {type(old_op).__name__} -> {swap.__name__}",
                            source=mutated,
                        )
                    )
            self.generic_visit(node)

        def visit_Constant(self, node: ast.Constant) -> None:
            if (
                self.current_func
                and isinstance(node.value, int)
                and not isinstance(node.value, bool)
            ):
                if node.value in {0, 1, 11, 16, 65535}:
                    old_val = node.value
                    new_val = old_val + 1 if old_val != 65535 else 65534
                    node.value = new_val
                    mutated = ast.unparse(copy.deepcopy(tree))
                    node.value = old_val
                    mutants.append(
                        Mutant(
                            rel_file=rel_file,
                            function=self.current_func,
                            line=node.lineno,
                            description=f"Const {old_val} -> {new_val}",
                            source=mutated,
                        )
                    )
            self.generic_visit(node)

    _Finder().visit(tree)
    return mutants


def run_mutation_audit(*, max_mutants: int = 40) -> int:
    all_mutants: list[Mutant] = []
    for rel_file, funcs in TARGET_FUNCTIONS.items():
        all_mutants.extend(_collect_mutants(rel_file, funcs))

    selected = all_mutants[:max_mutants]
    print(f"Collected {len(all_mutants)} mutants; evaluating {len(selected)}...")

    killed = 0
    survived: list[Mutant] = []

    with tempfile.TemporaryDirectory(prefix="dfg_mut_") as tmp_str:
        sandbox = Path(tmp_str) / "repo"
        shutil.copytree(
            REPO_ROOT / "DefFileGenerator",
            sandbox / "DefFileGenerator",
            ignore=shutil.ignore_patterns("__pycache__"),
        )
        shutil.copytree(
            REPO_ROOT / "tests", sandbox / "tests", ignore=shutil.ignore_patterns("__pycache__")
        )
        (sandbox / "pyproject.toml").write_text(
            (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8"), encoding="utf-8"
        )

        env = os.environ.copy()
        env["PYTHONPATH"] = str(sandbox)
        basetemp = Path(tmp_str) / "pytest_tmp"

        for idx, mutant in enumerate(selected, 1):
            target_path = sandbox / mutant.rel_file
            orig_bytes = target_path.read_bytes()
            try:
                target_path.write_text(mutant.source, encoding="utf-8")
                try:
                    proc = subprocess.run(
                        [
                            sys.executable,
                            "-m",
                            "pytest",
                            "-p",
                            "no:cacheprovider",
                            "--basetemp",
                            str(basetemp),
                            "-x",
                            "-q",
                            *DEFAULT_TEST_SUITES,
                        ],
                        cwd=str(sandbox),
                        env=env,
                        capture_output=True,
                        text=True,
                        timeout=60,
                    )
                    is_killed = proc.returncode != 0
                except subprocess.TimeoutExpired:
                    is_killed = True
                if is_killed:
                    killed += 1
                    status = "KILLED"
                else:
                    survived.append(mutant)
                    status = "SURVIVED"
                print(
                    f"[{idx:02d}/{len(selected)}] {status}: {mutant.rel_file}:{mutant.line} ({mutant.function}) {mutant.description}"
                )
            finally:
                target_path.write_bytes(orig_bytes)

    score = (killed / len(selected) * 100.0) if selected else 100.0
    print(
        f"\nMutation summary: killed={killed}/{len(selected)} ({score:.1f}%), survived={len(survived)}"
    )
    for item in survived:
        print(f"  SURVIVED: {item.rel_file}:{item.line} ({item.function}) -> {item.description}")
    return 1 if survived else 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--max-mutants", type=int, default=40)
    args = parser.parse_args()
    return run_mutation_audit(max_mutants=args.max_mutants)


if __name__ == "__main__":
    raise SystemExit(main())
