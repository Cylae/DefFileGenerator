"""Freeze and compare physical catalog bytes and the legacy Classic conversion."""

from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import subprocess
import sys
import time
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

BASE = "eecac655bd4f2ff13843b39e59e6bf7f6610aa42"
REGISTRY = ROOT / "benchmarks" / "golden"


def digest(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def snapshot() -> dict[str, dict[str, Any]]:
    from DefFileGenerator.webdynsun_ini import render_webdynsun_ini_from_rows

    names = (
        subprocess.check_output(
            ["git", "ls-files", "-z", "--", "production", "catalog", "tests/fixtures", "examples"],
            cwd=ROOT,
            timeout=30,
        )
        .decode()
        .strip("\0")
        .split("\0")
    )
    result: dict[str, dict[str, Any]] = {"csv": {}, "ini": {}, "fixtures": {}}
    for name in names:
        path = ROOT / name
        kind = path.suffix.lower()[1:]
        if not name.startswith(("production/", "catalog/")):
            kind = "fixtures"
        if kind not in result:
            continue
        data = path.read_bytes()
        record: list[str | int] = [digest(data), len(data)]
        if kind == "csv":
            rows = list(
                csv.reader(io.StringIO(data.decode("utf8"), newline=""), delimiter=";", strict=True)
            )
            if not rows or rows[0][0] != "Modbus":
                raise ValueError(f"Unrecognized reference {name}")
            rendered, skips = render_webdynsun_ini_from_rows(rows[1:], split_64bit=False)
            record.extend(
                [
                    len(rows) - 1,
                    digest(rendered.encode()),
                    len(skips),
                    digest(json.dumps(skips, ensure_ascii=False).encode()),
                ]
            )
        result[kind][name] = record
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--freeze", action="store_true", help="Create a new baseline, never overwrite"
    )
    options = parser.parse_args()
    start = time.monotonic()
    if options.freeze:
        if (
            subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=ROOT, timeout=15)
            .decode()
            .strip()
            != BASE
        ):
            raise ValueError("Check out the baseline first")
        subprocess.run(
            [
                "git",
                "diff",
                "--exit-code",
                BASE,
                "--",
                "DefFileGenerator",
                "production",
                "catalog",
                "tests/fixtures",
                "examples",
            ],
            cwd=ROOT,
            check=True,
            timeout=60,
        )
        REGISTRY.mkdir(exist_ok=False)
    actual = snapshot()
    changes = 0
    for group, values in actual.items():
        path = REGISTRY / (group + ".json")
        if options.freeze:
            with path.open("x", encoding="utf-8", newline="\n") as out:
                json.dump(values, out, sort_keys=True, indent=1, ensure_ascii=False)
                out.write("\n")
        expected = json.loads(path.read_bytes())
        for name in sorted(values.keys() | expected.keys()):
            if values.get(name) != expected.get(name):
                print(
                    json.dumps(
                        {"path": name, "baseline": expected.get(name), "actual": values.get(name)}
                    )
                )
                changes += 1
        print(f"{group}={len(values)} registry_sha256={digest(path.read_bytes())}")
    print(f"changes={changes} elapsed_seconds={time.monotonic() - start:.3f}")
    return int(changes != 0)


if __name__ == "__main__":
    raise SystemExit(main())
