"""Compare three evidence handoffs using identical PM rows. No gateway is contacted."""

from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import os
import platform
import sqlite3
import statistics
import subprocess
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
MODES = ("memory", "worker", "sqlite")


def peak_kib() -> int:
    if sys.platform == "win32":
        import ctypes
        from ctypes import wintypes

        class Counters(ctypes.Structure):
            _fields_ = [
                ("cb", wintypes.DWORD),
                ("faults", wintypes.DWORD),
                ("peak", ctypes.c_size_t),
                ("current", ctypes.c_size_t),
                *((f"quota{i}", ctypes.c_size_t) for i in range(6)),
            ]

        counters = Counters()
        counters.cb = ctypes.sizeof(counters)
        if not ctypes.windll.psapi.GetProcessMemoryInfo(
            ctypes.c_void_p(-1), ctypes.byref(counters), counters.cb
        ):
            raise ctypes.WinError()
        return int(counters.peak // 1024)
    import resource

    value = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    return int(value // 1024 if sys.platform == "darwin" else value)


def pack(value: Any) -> bytes:
    return json.dumps(value, separators=(",", ":"), ensure_ascii=False, allow_nan=False).encode()


@dataclass(frozen=True, slots=True)
class Fact:
    digest: str
    line: int
    fc: int
    address: int
    kind: str
    fields: tuple[str, ...]

    @classmethod
    def parse(cls, record: list[Any]) -> Fact:
        digest, index, row = record
        if type(index) is not int or index < 2 or len(digest) != 64 or len(row) != 11:
            raise ValueError("Invalid source or row")
        fc, address = int(row[1]), int(row[2].split("_")[0])
        if fc not in range(1, 5) or not 0 <= address <= 65535 or not row[3]:
            raise ValueError("Invalid register")
        return cls(digest, index, fc, address, row[3], tuple(row))


def extract(documents: list[str]) -> list[list[Any]]:
    records: list[list[Any]] = []
    for doc in documents:
        digest = hashlib.sha256(doc.encode()).hexdigest()
        rows = csv.reader(io.StringIO(doc, newline=""), delimiter=";", strict=True)
        header = next(rows)
        if header[0] != "Modbus" or len(header) != 11:
            raise ValueError("Invalid header")
        records.extend([digest, i, row] for i, row in enumerate(rows, 2))
    return records


def child(action: str, data: bytes) -> bytes:
    return subprocess.run(
        [sys.executable, "-I", str(Path(__file__).resolve()), action],
        input=data,
        stdout=subprocess.PIPE,
        check=True,
        timeout=120,
        cwd=ROOT,
    ).stdout


def run_trial(mode: str, inputs: list[str]) -> dict[str, Any]:
    start = time.perf_counter_ns()
    child_peak = 0
    storage = 0
    if mode == "worker":
        response = child("parse", pack(inputs))
        records, child_peak = json.loads(response)
        storage = len(response)
    else:
        records = extract(inputs)
        if mode == "sqlite":
            db = sqlite3.connect(":memory:")
            try:
                db.execute(
                    "CREATE TABLE facts(doc TEXT, line INTEGER, cells BLOB, UNIQUE(doc,line))"
                )
                db.executemany(
                    "INSERT INTO facts VALUES (?,?,?)",
                    ((digest, line, pack(row)) for digest, line, row in records),
                )
                db.commit()
                records = [
                    [doc, line, json.loads(row)]
                    for doc, line, row in db.execute(
                        "SELECT doc,line,cells FROM facts ORDER BY rowid"
                    )
                ]
                storage = (
                    db.execute("PRAGMA page_count").fetchone()[0]
                    * db.execute("PRAGMA page_size").fetchone()[0]
                )
            finally:
                db.close()
    facts = [Fact.parse(record) for record in records]
    output = pack([[f.digest, f.line, f.fc, f.address, f.kind, f.fields] for f in facts])
    checksum = hashlib.sha256(output).hexdigest()
    return dict(
        elapsed_ms=(time.perf_counter_ns() - start) / 1e6,
        peak_kib=peak_kib(),
        worker_peak_kib=child_peak,
        transfer_bytes=storage,
        result_bytes=len(output),
        rows=len(facts),
        digest=checksum,
    )


def measure(repeats: int, count: int) -> None:
    paths = sorted((ROOT / "production").glob("**/*.csv"))
    if not 1 <= count <= len(paths) or not 1 <= repeats <= 50:
        raise ValueError("Invalid document count or repetitions")
    selected = [paths[i * len(paths) // count] for i in range(count)]
    docs = [path.read_bytes().decode("utf-8") for path in selected]
    data = pack(docs)
    samples: dict[str, list[dict[str, Any]]] = {m: [] for m in MODES}
    for i in range(repeats):
        for j in range(len(MODES)):
            mode = MODES[(i + j) % len(MODES)]
            start = time.perf_counter_ns()
            result = json.loads(child(mode, data))
            result["cold_ms"] = (time.perf_counter_ns() - start) / 1e6
            samples[mode].append(result)
    if len({s["digest"] for group in samples.values() for s in group}) != 1:
        raise ValueError("Result divergence")
    summary = {}
    for mode, group in samples.items():
        seconds = statistics.median(s["elapsed_ms"] for s in group) / 1000
        summary[mode] = dict(
            median_ms=round(seconds * 1000, 3),
            cold_ms=round(statistics.median(s["cold_ms"] for s in group), 3),
            docs_per_s=round(count / seconds, 1),
            rows_per_s=round(group[0]["rows"] / seconds, 1),
            peak_kib=max(s["peak_kib"] for s in group),
            worker_peak_kib=max(s["worker_peak_kib"] for s in group),
            transfer_bytes=max(s["transfer_bytes"] for s in group),
        )
    print(
        json.dumps(
            dict(
                python=platform.python_version(),
                os=platform.platform(),
                logical_cpus=os.cpu_count(),
                documents=count,
                input_bytes=len(data),
                fixture_sha256=hashlib.sha256(data).hexdigest(),
                summary=summary,
                samples=samples,
            ),
            indent=2,
        )
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "action", nargs="?", choices=[*MODES, "parse", "compare"], default="compare"
    )
    parser.add_argument("--repeats", type=int, default=5)
    parser.add_argument("--count", type=int, default=24)
    args = parser.parse_args()
    if args.action == "compare":
        measure(args.repeats, args.count)
    else:
        payload = json.load(sys.stdin.buffer)
        if args.action == "parse":
            values = extract(payload)
            sys.stdout.buffer.write(pack([values, peak_kib()]))
        else:
            sys.stdout.buffer.write(pack(run_trial(args.action, payload)))
