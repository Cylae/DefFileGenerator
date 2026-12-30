"""Measure the existing paired CLI path with a fresh process and output directory."""

from __future__ import annotations

import hashlib
import json
import statistics
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "tests" / "fixtures" / "chint_dtsu666_sample.json"


def trial(directory: Path) -> tuple[float, dict[str, str]]:
    csv_path = directory / "meter.csv"
    ini_path = directory / "meter.ini"
    args = [
        sys.executable,
        "-m",
        "DefFileGenerator.main",
        "compile",
        str(SOURCE),
        "--manufacturer",
        "CHINT",
        "--model",
        "DTSU666",
        "--category",
        "Meter",
        "-o",
        str(csv_path),
        "--emit-ini",
        str(ini_path),
    ]
    start = time.perf_counter()
    result = subprocess.run(args, cwd=ROOT, timeout=120, capture_output=True)
    elapsed = time.perf_counter() - start
    if result.returncode:
        sys.stderr.buffer.write(result.stderr)
        raise SystemExit(result.returncode)
    return elapsed, {
        path.name: hashlib.sha256(path.read_bytes()).hexdigest() for path in (csv_path, ini_path)
    }


def main() -> None:
    samples = []
    expected = None
    for _ in range(3):
        with tempfile.TemporaryDirectory() as work:
            elapsed, outcome = trial(Path(work))
        if expected is not None and expected != outcome:
            raise ValueError("Repeated conversions diverged")
        expected = outcome
        samples.append(elapsed)
    print(
        json.dumps(
            {
                "input": hashlib.sha256(SOURCE.read_bytes()).hexdigest(),
                "seconds": samples,
                "median": statistics.median(samples),
                "outputs": expected,
            },
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
