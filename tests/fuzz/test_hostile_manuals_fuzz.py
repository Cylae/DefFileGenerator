"""Deterministic hostile-manual fuzzing suite against Extractor and Generator."""

from __future__ import annotations

import csv
from pathlib import Path

import pytest

from DefFileGenerator.def_gen import GeneratorConfig, run_generator
from DefFileGenerator.production_governor import verify_file_pillars
from scripts.generate_hostile_manuals import generate_corpus

_FORMULA_PREFIXES = ("=", "+", "-", "@", "|", "%", "\uff1d", "\uff0b", "\uff0d", "\uff20")


def test_hostile_manual_corpus_is_deterministic(tmp_path: Path) -> None:
    """Two runs with the same seed must produce byte-for-byte identical SHA-256 digests."""
    first = generate_corpus(tmp_path / "run_a", count=50, seed=42)
    second = generate_corpus(tmp_path / "run_b", count=50, seed=42)

    assert first["count"] == 50
    assert [(f["filename"], f["sha256"]) for f in first["files"]] == [
        (f["filename"], f["sha256"]) for f in second["files"]
    ]


def test_fuzz_corpus_handles_all_50_hostile_manuals_safely(tmp_path: Path) -> None:
    """Every hostile manual must either emit a safe CSV or fail cleanly without crashing."""
    corpus_dir = tmp_path / "corpus"
    out_dir = tmp_path / "out"
    out_dir.mkdir()
    manifest = generate_corpus(corpus_dir, count=50, seed=42)

    succeeded = 0
    failed = 0
    for item in manifest["files"]:
        idx = int(item["index"])
        src = corpus_dir / item["filename"]
        out_csv = out_dir / f"INV_FuzzCorp_Case{idx:03d}.csv"
        diagnostics: list[dict[str, object]] = []
        ok = run_generator(
            GeneratorConfig(
                input_file=str(src),
                output=str(out_csv),
                manufacturer="FuzzCorp",
                model=f"Case{idx:03d}",
                category="Inverter",
                strict_validation=True,
                diagnostics=diagnostics,
            )
        )
        if not ok:
            failed += 1
            assert not out_csv.exists(), f"Failed run should not emit {out_csv}"
            continue

        succeeded += 1
        ok_pillars, errors = verify_file_pillars(out_csv, strict_crlf=True)
        assert ok_pillars, f"{item['filename']} emitted invalid SunPM CSV: {errors}"

        # Assert DDE formula injection neutralization on every generated string cell.
        raw_rows = list(csv.reader(out_csv.read_text(encoding="utf-8").splitlines(), delimiter=";"))
        for row in raw_rows[1:]:
            for col_idx in (5, 6, 9):
                cell = row[col_idx].lstrip()
                assert not cell.startswith(_FORMULA_PREFIXES), (
                    f"Unescaped formula cell in {item['filename']}: {row[col_idx]!r}"
                )

    assert succeeded > 0
    assert failed > 0
    assert succeeded + failed == 50


def test_failed_hostile_generation_preserves_existing_output(tmp_path: Path) -> None:
    """Failed generation on malformed inputs must leave pre-existing valid output intact."""
    corpus_dir = tmp_path / "corpus"
    manifest = generate_corpus(corpus_dir, count=10, seed=42)
    malformed = [
        corpus_dir / item["filename"]
        for item in manifest["files"]
        if item["category"] in {"malformed_json_and_truncated", "hostile_xml"}
    ]
    assert malformed

    sentinel = "PRESERVED_VALID_OUTPUT\r\n"
    for idx, src in enumerate(malformed):
        target = tmp_path / f"INV_FuzzCorp_Existing{idx:02d}.csv"
        target.write_bytes(sentinel.encode("utf-8"))
        ok = run_generator(
            GeneratorConfig(
                input_file=str(src),
                output=str(target),
                manufacturer="FuzzCorp",
                model=f"Existing{idx:02d}",
                category="Inverter",
                strict_validation=True,
            )
        )
        if not ok:
            assert target.read_bytes() == sentinel.encode("utf-8")
            with pytest.raises(FileNotFoundError):
                (tmp_path / f"{target.name}.tmp").read_bytes()
