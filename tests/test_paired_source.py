"""Approval, evidence and file identity checks for paired source intake."""

from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
from pathlib import Path
from typing import Any

import pytest

from DefFileGenerator.core.paired_source import load_profile, read_bound, validate_profile

ROOT = Path(__file__).resolve().parents[1]
ABB = ROOT / "profiles" / "abb-b23.json"
HUAWEI = ROOT / "profiles" / "huawei-m1.json"


def _pin(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _check(tmp_path: Path, obj: Any, source_root: Path = ROOT) -> dict[str, Any]:
    path = tmp_path / "candidate.json"
    data = obj if isinstance(obj, bytes) else json.dumps(obj).encode()
    path.write_bytes(data)
    return load_profile(path, source_root, _pin(data))


def test_reviewed_pdf_slices() -> None:
    for profile, page, rows, addresses, kinds in (
        (ABB, 81, [2, 3, 4], ["5000", "5004", "5008"], ["U64", "U64", "I64"]),
        (HUAWEI, 15, [5, 6, 7], ["30070", "30071", "30072"], ["U16"] * 3),
    ):
        data = profile.read_bytes()
        reviewed = load_profile(profile, ROOT, _pin(data))
        assert reviewed == json.loads(data)
        points = reviewed["points"]
        assert [p["address"] for p in points] == addresses
        assert [p["kind"] for p in points] == kinds
        for point, row in zip(points, rows, strict=True):
            proof = point["provenance"]
            assert proof["needs_review"] is False
            assert any(
                ref["page"] == page and ref["row"] == row and "address" in ref["fields"]
                for ref in proof["evidence"]
            )
    abb = json.loads(ABB.read_bytes())
    assert [int(p["sentinels"][0]) for p in abb["points"]] == [
        2**64 - 1,
        2**64 - 1,
        2**63 - 1,
    ]


def test_pin_covers_original_bytes(tmp_path: Path) -> None:
    data = ABB.read_bytes()
    path = tmp_path / "edited.json"
    path.write_bytes(data + b"\n")
    for digest in (_pin(data), _pin(path.read_bytes()).upper(), "0", ""):
        with pytest.raises(ValueError, match="SHA-256"):
            load_profile(path, ROOT, digest)


@pytest.mark.parametrize(
    "raw",
    [
        b"{}",
        b"null",
        b"[]",
        b'{"a":1,"a":2}',
        b'{"a":NaN}',
        b'{"a":Infinity}',
        b"\xef\xbb\xbf{}",
        b"\xfe",
        b"\0",
        b"[" * 1500 + b"]" * 1500,
    ],
)
def test_malformed_envelopes_fail_closed(tmp_path: Path, raw: bytes) -> None:
    with pytest.raises(ValueError):
        _check(tmp_path, raw)


@pytest.mark.parametrize(
    ("section", "key", "invalid"),
    [
        ("profile", "version", True),
        ("profile", "version", 1.0),
        ("profile", "points", []),
        ("profile", "manufacturer", "Different vendor"),
        ("profile", "transport", "TCP"),
        ("profile", "unresolved", []),
        ("source", "authority", 3),
        ("source", "authority", True),
        ("source", "origin", "https://example.org/secret?key=hidden"),
        ("source", "size_bytes", 1),
        ("source", "published", "2026-02-30"),
        ("source", "revision", "other"),
        ("source", "applicability", []),
        ("source", "relative_path", "../sources/ABB/manual.pdf"),
        ("source", "relative_path", "sources/ABB/../../manual.pdf"),
        ("source", "relative_path", "sources/ABB/manual.pdf:stream"),
        ("scope", "firmware", "unknown"),
        ("scope", "options", ""),
        ("scope", "model", "B24"),
        ("point", "fc", True),
        ("point", "name", "\ud800"),
        ("point", "count", 4.0),
        ("point", "gain", 0.01),
        ("point", "write_fc", False),
        ("point", "sentinels", [123]),
        ("point", "fixed_value", 0),
        ("proof", "review_ref", None),
        ("proof", "needs_review", 0),
        ("proof", "needs_review", True),
        ("proof", "method", "ocr"),
        ("proof", "evidence", []),
        ("proof", "raw_quote", "a" * 513),
        ("proof", "confidence", {}),
        ("confidence", "address", False),
        ("confidence", "address", 1e300),
        ("confidence", "address", None),
        ("reference", "page", False),
        ("reference", "page", 0),
        ("reference", "page", 10001),
        ("reference", "sheet", "Sheet1"),
        ("reference", "table", None),
        ("reference", "row", 0),
        ("reference", "sha256", "0" * 64),
        ("reference", "locator", ""),
        ("reference", "fields", ["missing"]),
        ("reference", "fields", ["fc", "fc"]),
    ],
)
def test_reviews_are_structural_even_with_matching_pin(
    tmp_path: Path, section: str, key: str, invalid: Any
) -> None:
    record = json.loads(ABB.read_bytes())
    source = next(iter(record["sources"].values()))
    point = record["points"][0]
    proof = point["provenance"]
    sections = {
        "profile": record,
        "source": source,
        "scope": source["applicability"][0],
        "point": point,
        "proof": proof,
        "confidence": proof["confidence"],
        "reference": proof["evidence"][0],
    }
    sections[section][key] = invalid
    with pytest.raises(ValueError):
        _check(tmp_path, record)


def test_complete_evidence_required(tmp_path: Path) -> None:
    record = json.loads(ABB.read_bytes())
    evidence = record["points"][1]["provenance"]["evidence"]
    for ref in evidence:
        if "address" in ref["fields"]:
            ref["fields"].remove("address")
    with pytest.raises(ValueError, match="address"):
        _check(tmp_path, record)


def test_archive_drift_fails_before_publication(tmp_path: Path) -> None:
    record = json.loads(ABB.read_bytes())
    source = next(iter(record["sources"].values()))
    file = tmp_path / source["relative_path"]
    file.parent.mkdir(parents=True)
    source_manifest = (ROOT / "sources" / "MANIFEST.json").read_bytes()
    (tmp_path / "sources" / "MANIFEST.json").write_bytes(source_manifest)
    file.write_bytes(b"%PDF-1.6\n" + b"x" * (source["size_bytes"] - 15) + b"%%EOF\n")
    assert file.stat().st_size == source["size_bytes"]
    with pytest.raises(ValueError, match="SHA-256"):
        _check(tmp_path, record, tmp_path)


@pytest.mark.parametrize("change", ["absent", "duplicate", "stale"])
def test_manifest_confirmation_is_independent(tmp_path: Path, change: str) -> None:
    record = json.loads(ABB.read_bytes())
    docs = json.loads((ROOT / "sources" / "MANIFEST.json").read_bytes())["documents"]
    abb = next(d for d in docs if d["document_id"] == "SRC-ABB-001")
    if change == "absent":
        docs.remove(abb)
    elif change == "duplicate":
        docs.append(abb)
    else:
        abb["sha256"] = "9" * 64
    (tmp_path / "sources").mkdir()
    (tmp_path / "sources" / "MANIFEST.json").write_text(
        json.dumps({"documents": docs}), encoding="utf-8"
    )
    with pytest.raises(ValueError, match="manifest"):
        _check(tmp_path, record, tmp_path)


def test_worker_response_is_revalidated_without_files() -> None:
    record = json.loads(HUAWEI.read_bytes())
    before = json.dumps(record)
    assert list(map(validate_profile, [record])) == [None]
    assert json.dumps(record) == before
    record["points"][0]["provenance"]["evidence"].reverse()
    with pytest.raises(ValueError, match="order"):
        validate_profile(record)


def test_point_limit_applies_before_semantic_checks() -> None:
    record = json.loads(ABB.read_bytes())
    record["points"] = [None] * 50001
    with pytest.raises(ValueError, match="50000"):
        validate_profile(record)


def test_standalone_worker_stdout_and_errors(tmp_path: Path) -> None:
    worker = ROOT / "DefFileGenerator/core/paired_source.py"
    payload = ABB.read_bytes()
    path = tmp_path / "space and Unicode Ω.json"
    path.write_bytes(payload)

    def invoke(*args: str) -> subprocess.CompletedProcess[bytes]:
        return subprocess.run(
            [sys.executable, "-I", str(worker), *args],
            cwd=tmp_path,
            capture_output=True,
            check=False,
            timeout=10,
        )

    complete = invoke(str(path), str(ROOT), _pin(payload))
    assert complete.returncode == 0, complete.stderr
    assert complete.stdout == payload
    assert complete.stderr == b""
    invalid = json.loads(payload)
    next(iter(invalid["sources"].values()))["published"] = "sensitive-detail"
    path.write_text(json.dumps(invalid), encoding="utf-8")
    for rejected in (
        invoke(),
        invoke(str(path), str(ROOT), _pin(payload)),
        invoke(str(path), str(ROOT), _pin(path.read_bytes())),
    ):
        assert rejected.returncode == 1
        assert not rejected.stdout
        assert 0 < len(rejected.stderr) <= 512
        assert b"sensitive-detail" not in rejected.stderr
        assert b"Traceback" not in rejected.stderr


def test_rewritten_file_is_read_as_a_fresh_snapshot(tmp_path: Path) -> None:
    path = tmp_path / "updated.json"
    path.write_bytes(b"first")
    previous = path.stat().st_mtime_ns
    path.write_bytes(b"second")
    os.utime(path, ns=(previous, previous + 1000000000))
    assert read_bound(path, 6) == b"second"


def test_regular_file_identity_and_limits(tmp_path: Path) -> None:
    path = tmp_path / "file.json"
    path.write_bytes(b"{}")
    assert read_bound(path, 2) == b"{}"
    for invalid in [path.parent, path.parent / ".." / path.parent.name / path.name]:
        with pytest.raises(ValueError):
            read_bound(invalid, 2)
    for limit in [True, -1, 0, 1]:
        with pytest.raises(ValueError):
            read_bound(path, limit)
    alias = tmp_path / "alias"
    os.link(path, alias)
    for linked in (path, alias):
        with pytest.raises(ValueError):
            read_bound(linked, 2)


def test_links_in_any_component_are_rejected(tmp_path: Path) -> None:
    target = tmp_path / "real"
    target.mkdir()
    path = target / "file"
    path.write_bytes(b"data")
    alias = tmp_path / "alias"
    if os.name == "nt":
        import _winapi

        _winapi.CreateJunction(str(target), str(alias))
    else:
        alias.symlink_to(target, target_is_directory=True)
        other = tmp_path / "direct"
        other.symlink_to(path)
        with pytest.raises(ValueError):
            read_bound(other, 4)
    with pytest.raises(ValueError):
        read_bound(alias / "file", 4)
