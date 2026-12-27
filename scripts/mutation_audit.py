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
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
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
        "apply_byte_order",
        "parse_scaling_expression",
        "canonicalize_unit",
    },
    "DefFileGenerator/core/validator.py": {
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


def run_mutation_audit(
    *, max_mutants: int = 80, min_kill_rate: float = 90.0, workers: int = 4
) -> int:
    by_file: dict[str, list[Mutant]] = {}
    all_mutants: list[Mutant] = []
    for rel_file, funcs in TARGET_FUNCTIONS.items():
        collected = _collect_mutants(rel_file, funcs)
        by_file[rel_file] = collected
        all_mutants.extend(collected)

    selected = _select_balanced_mutants(by_file, max_mutants)
    print(
        f"Collected {len(all_mutants)} mutants across {len(by_file)} modules; evaluating {len(selected)}...",
        flush=True,
    )

    killed = 0
    survived: list[Mutant] = []
    worker_count = max(1, min(workers, len(selected) or 1))
    print_lock = threading.Lock()

    with tempfile.TemporaryDirectory(prefix="dfg_mut_") as tmp_str:
        tmp_root = Path(tmp_str)
        sandboxes = [tmp_root / f"repo_{w}" for w in range(worker_count)]
        basetemps = [tmp_root / f"pytest_tmp_{w}" for w in range(worker_count)]
        for sb in sandboxes:
            _prepare_sandbox(sb)

        slot_queue: list[int] = list(range(worker_count))
        slot_lock = threading.Lock()

        def _eval_mutant(idx: int, mutant: Mutant) -> tuple[int, Mutant, bool]:
            with slot_lock:
                slot = slot_queue.pop(0)
            sandbox = sandboxes[slot]
            basetemp = basetemps[slot]
            target_path = sandbox / mutant.rel_file
            orig_bytes = target_path.read_bytes()
            suites = TARGET_SUITES.get(mutant.rel_file, DEFAULT_TEST_SUITES)
            env = os.environ.copy()
            env["PYTHONPATH"] = str(sandbox)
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
                            *suites,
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
            finally:
                target_path.write_bytes(orig_bytes)
                with slot_lock:
                    slot_queue.append(slot)
            return idx, mutant, is_killed

        with ThreadPoolExecutor(max_workers=worker_count) as pool:
            futures = [
                pool.submit(_eval_mutant, idx, mutant) for idx, mutant in enumerate(selected, 1)
            ]
            for fut in as_completed(futures):
                idx, mutant, is_killed = fut.result()
                if is_killed:
                    killed += 1
                    status = "KILLED"
                else:
                    survived.append(mutant)
                    status = "SURVIVED"
                with print_lock:
                    print(
                        f"[{idx:02d}/{len(selected)}] {status}: {mutant.rel_file}:{mutant.line} ({mutant.function}) {mutant.description}",
                        flush=True,
                    )

    score = (killed / len(selected) * 100.0) if selected else 100.0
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
    parser.add_argument("--min-kill-rate", type=float, default=90.0)
    parser.add_argument("--workers", type=int, default=4)
    args = parser.parse_args()
    return run_mutation_audit(
        max_mutants=args.max_mutants,
        min_kill_rate=args.min_kill_rate,
        workers=args.workers,
    )


if __name__ == "__main__":
    raise SystemExit(main())
