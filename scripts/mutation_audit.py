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
import os
import shutil
import subprocess
import sys
import tempfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from queue import SimpleQueue
from xml.etree.ElementTree import ParseError

from defusedxml import ElementTree

REPO_ROOT = Path(__file__).resolve().parents[1]

TARGET_FUNCTIONS: dict[str, set[str]] = {
    "DefFileGenerator/core/types_and_addresses.py": {
        "validate_type",
        "validate_address",
        "get_register_count",
    },
    "DefFileGenerator/core/protocol_intel.py": {
        "resolve_modicon_address",
        "apply_byte_order",
        "parse_scaling_expression",
        "canonicalize_unit",
    },
    "DefFileGenerator/core/validator.py": {
        "validate_row_tag",
        "_detect_csv_encoding",
        "validate_csv_text_detailed",
        "validate_row_info1",
        "validate_row_address",
    },
    "DefFileGenerator/core/compiler.py": {
        "compute_quality_scorecard",
        "compile_ir",
        "compile_rows",
    },
    "DefFileGenerator/core/ir.py": {
        "validate_ir_schema",
        "_parse_address_parts",
        "ir_from_extracted_rows",
        "ir_to_webdyn_rows",
    },
    "DefFileGenerator/webdynsun_ini.py": {
        "_map_action_to_webdynsun",
        "render_webdynsun_ini_from_rows",
        "verify_webdynsun_ini",
    },
    "DefFileGenerator/production_governor.py": {
        "verify_file_pillars",
    },
    "DefFileGenerator/extractors/security.py": {
        "_check_zip_member_path",
        "is_delimited_text",
        "_check_excel_archive",
    },
    "DefFileGenerator/virtual_lab/modbus_sim.py": {
        "encode_u32",
        "encode_f32",
        "decode_registers",
        "decode_typed_value",
    },
    "DefFileGenerator/virtual_lab/live_prober.py": {
        "crc16_modbus",
        "verify_crc16",
        "_validate_int_bounds",
        "_validate_read_span",
    },
}

TARGET_SUITES: dict[str, list[str]] = {
    "DefFileGenerator/core/types_and_addresses.py": [
        "tests/test_address_edge.py",
        "tests/test_def_gen.py",
        "tests/test_def_gen_edge.py",
    ],
    "DefFileGenerator/core/protocol_intel.py": [
        "tests/test_protocol_intel.py",
    ],
    "DefFileGenerator/core/validator.py": [
        "tests/test_validation_detailed.py",
        "tests/test_5pillars_strict_certification.py",
        "tests/test_def_gen_edge.py",
    ],
    "DefFileGenerator/core/compiler.py": [
        "tests/test_definition_compiler.py",
        "tests/test_ir_v3_and_backends.py",
    ],
    "DefFileGenerator/core/ir.py": [
        "tests/test_ir_v3_and_backends.py",
    ],
    "DefFileGenerator/webdynsun_ini.py": [
        "tests/test_webdynsun_ini.py",
    ],
    "DefFileGenerator/production_governor.py": [
        "tests/test_5pillars_strict_certification.py",
    ],
    "DefFileGenerator/extractors/security.py": [
        "tests/test_adversarial_security.py",
        "tests/test_bombs.py",
    ],
    "DefFileGenerator/virtual_lab/modbus_sim.py": [
        "tests/test_virtual_modbus.py",
        "tests/virtual_lab/test_closed_loop.py",
    ],
    "DefFileGenerator/virtual_lab/live_prober.py": [
        "tests/virtual_lab/test_live_prober.py",
        "tests/virtual_lab/test_closed_loop.py",
    ],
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
                    mutated = ast.unparse(tree)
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


def _select_balanced_mutants(by_file: dict[str, list[Mutant]], max_mutants: int) -> list[Mutant]:
    """Select mutants round-robin across target modules so every module is represented."""
    selected: list[Mutant] = []
    queues = [list(items) for items in by_file.values() if items]
    while queues and len(selected) < max_mutants:
        next_queues: list[list[Mutant]] = []
        for q in queues:
            if len(selected) >= max_mutants:
                break
            selected.append(q.pop(0))
            if q:
                next_queues.append(q)
        queues = next_queues
    return selected


def _prepare_sandbox(sandbox: Path) -> None:
    shutil.copytree(
        REPO_ROOT / "DefFileGenerator",
        sandbox / "DefFileGenerator",
        ignore=shutil.ignore_patterns("__pycache__"),
    )
    shutil.copytree(
        REPO_ROOT / "tests",
        sandbox / "tests",
        ignore=shutil.ignore_patterns("__pycache__"),
    )
    (sandbox / "pyproject.toml").write_text(
        (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8"),
        encoding="utf-8",
    )

    # The Classic INI suite validates this real range and its version manifests.
    shutil.copytree(REPO_ROOT / "production/FoxESS", sandbox / "production/FoxESS")


def _run_tests(sandbox: Path, suites: list[str]) -> bool:
    """Return whether an actual test failed, rejecting all infrastructure errors."""
    env = dict(os.environ, PYTHONPATH=str(sandbox), PYTHONDONTWRITEBYTECODE="1")
    for key in ("PYTEST_ADDOPTS", "COVERAGE_PROCESS_START", "ENABLE_NETWORK_SHARE_TESTS"):
        env.pop(key, None)
    report = sandbox / "junit.xml"
    report.unlink(missing_ok=True)
    proc = subprocess.run(
        [
            sys.executable,
            "-B",
            "-m",
            "pytest",
            "-p",
            "no:cacheprovider",
            "--basetemp",
            str(sandbox / "pytest_tmp"),
            "--junitxml",
            str(report),
            "-x",
            "-q",
            "--tb=short",
            *suites,
        ],
        cwd=sandbox,
        env=env,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        encoding="utf-8",
        errors="replace",
        timeout=180,
    )
    if proc.returncode in (0, 1) and report.is_file():
        cases = ElementTree.parse(report).findall(".//testcase")
        if cases and not any(case.find("error") is not None for case in cases):
            failed = any(case.find("failure") is not None for case in cases)
            ran = any(case.find("skipped") is None for case in cases)
            if ran and proc.returncode == int(failed):
                if failed:
                    print(proc.stdout[-1000:], flush=True)
                return failed
    raise RuntimeError(f"Inconclusive pytest run (exit {proc.returncode}): {proc.stdout[-2000:]}")


def run_mutation_audit(
    *, max_mutants: int = 80, min_kill_rate: float = 100.0, workers: int = 4
) -> int:
    if (
        type(max_mutants) is not int
        or max_mutants < 1
        or type(workers) is not int
        or not 1 <= workers <= 16
        or type(min_kill_rate) not in (int, float)
        or not 0 < min_kill_rate <= 100
    ):
        print(
            "Expected a positive mutant count, 1..16 workers and a kill rate in (0, 100].",
            file=sys.stderr,
        )
        return 2

    by_file = {path: _collect_mutants(path, funcs) for path, funcs in TARGET_FUNCTIONS.items()}
    if not by_file or not all(by_file.values()):
        print("Mutation targets missing or empty.", file=sys.stderr)
        return 2
    selected = _select_balanced_mutants(by_file, max_mutants)
    print(
        f"Collected {sum(map(len, by_file.values()))} mutants across {len(by_file)} modules; evaluating {len(selected)}...",
        flush=True,
    )
    worker_count = min(workers, len(selected))
    survived: list[Mutant] = []
    killed = 0
    try:
        with tempfile.TemporaryDirectory(prefix="dfg_mut_") as tmp_str:
            available: SimpleQueue[Path] = SimpleQueue()
            sandbox = Path(tmp_str) / "repo_0"
            _prepare_sandbox(sandbox)
            suites = sorted(
                {
                    suite
                    for m in selected
                    for suite in TARGET_SUITES.get(m.rel_file, DEFAULT_TEST_SUITES)
                }
            )
            if _run_tests(sandbox, suites):
                print("Baseline failed without mutation.", file=sys.stderr)
                return 2
            print("Baseline passed.", flush=True)
            available.put(sandbox)
            for idx in range(1, worker_count):
                sandbox = Path(tmp_str) / f"repo_{idx}"
                _prepare_sandbox(sandbox)
                available.put(sandbox)

            def _eval_mutant(mutant: Mutant) -> bool:
                sandbox = available.get(timeout=180)
                try:
                    target = sandbox / mutant.rel_file
                    original = target.read_bytes()
                    try:
                        target.write_text(mutant.source, encoding="utf-8")
                        return _run_tests(
                            sandbox, TARGET_SUITES.get(mutant.rel_file, DEFAULT_TEST_SUITES)
                        )
                    finally:
                        target.write_bytes(original)
                finally:
                    available.put(sandbox)

            with ThreadPoolExecutor(max_workers=worker_count) as pool:
                futures = {pool.submit(_eval_mutant, m): m for m in selected}
                try:
                    for idx, fut in enumerate(as_completed(futures), 1):
                        mutant = futures[fut]
                        if fut.result():
                            killed += 1
                            status = "KILLED"
                        else:
                            survived.append(mutant)
                            status = "SURVIVED"
                        print(
                            f"[{idx:02d}/{len(selected)}] {status}: {mutant.rel_file}:{mutant.line} ({mutant.function}) {mutant.description}",
                            flush=True,
                        )
                finally:
                    for fut in futures:
                        fut.cancel()
    except (OSError, ParseError, RuntimeError, subprocess.TimeoutExpired) as exc:
        print(f"Mutation audit aborted: {exc}", file=sys.stderr)
        return 2

    score = killed / len(selected) * 100.0
    print(
        f"\nMutation summary: killed={killed}/{len(selected)} ({score:.1f}%), "
        f"survived={len(survived)}, min_kill_rate={min_kill_rate:.1f}%",
        flush=True,
    )
    for item in survived:
        print(f"  SURVIVED: {item.rel_file}:{item.line} ({item.function}) -> {item.description}")
    return 0 if score >= min_kill_rate else 1


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--max-mutants", type=int, default=80)
    parser.add_argument("--min-kill-rate", type=float, default=100.0)
    parser.add_argument("--workers", type=int, default=4)
    args = parser.parse_args()
    return run_mutation_audit(
        max_mutants=args.max_mutants,
        min_kill_rate=args.min_kill_rate,
        workers=args.workers,
    )


if __name__ == "__main__":
    raise SystemExit(main())
