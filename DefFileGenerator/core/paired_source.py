"""Verify pinned, reviewed register transcriptions and the original source archive."""

from __future__ import annotations

import hashlib
import json
import math
import os
import re
import stat
import sys
from datetime import date
from pathlib import Path
from typing import Any

_MIB = 1024 * 1024
_SOURCE_LIMIT = 25 * _MIB
_POINT_FIELDS = frozenset(
    "id name fc address basis kind order gain divisor offset unit tag action write_fc count "
    "sentinels provenance".split()
)
_OPTIONAL = frozenset("exponent scale_ref fixed_value enum excluded".split())
_SHA = re.compile("[0-9a-f]{64}")
_RESERVED = re.compile(r"(?i:CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|(?:COM|LPT)[1-9¹²³])")


def _component(value: str) -> None:
    if (
        not value
        or value.endswith((" ", "."))
        or _RESERVED.fullmatch(value.partition(".")[0].rstrip())
        or any(ord(c) < 32 or c in '<>:"/\\|?*' for c in value)
    ):
        raise ValueError("Unsafe path component. Check for traversal, streams or device names.")


def _inspect(path: Path) -> os.stat_result:
    if path.drive.startswith("\\\\") or (path.drive and not path.is_absolute()):
        raise ValueError("Network and drive-relative source paths are forbidden.")
    if os.name == "nt" and path.root and not path.drive:
        raise ValueError("Specify a full local drive path or a relative path.")
    full = path.absolute()
    if full.drive.startswith("\\\\") or len(full.parts) < 2:
        raise ValueError("Expected a local regular file.")
    current = Path(full.anchor)
    info = current.lstat()
    for part in full.parts[1:]:
        _component(part)
        current /= part
        info = current.lstat()
        if stat.S_ISLNK(info.st_mode) or (
            getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
        ):
            raise ValueError("Links and reparse points are forbidden in source paths.")
    if not stat.S_ISREG(info.st_mode) or info.st_nlink != 1:
        raise ValueError("Expected a regular source file with no hard links.")
    return info


def _identity(info: os.stat_result) -> tuple[int, ...]:
    return (
        info.st_dev,
        info.st_ino,
        info.st_mode,
        info.st_nlink,
        info.st_size,
        info.st_mtime_ns,
    )


def _open_local(path: str, flags: int) -> int:
    return os.open(path, flags | getattr(os, "O_NOFOLLOW", 0) | getattr(os, "O_NONBLOCK", 0))


def read_bound(path: Path, limit: int) -> bytes:
    """Read one nonempty local file and detect changes to the opened identity or pathname."""
    if type(limit) is not int or limit <= 0:
        raise ValueError("Invalid byte limit.")
    try:
        initial = _inspect(path)
        if not 0 < initial.st_size <= limit:
            raise ValueError(f"Expected a source file containing 1 to {limit} bytes.")
        expected = _identity(initial)
        with open(path, "rb", opener=_open_local) as stream:
            # Windows may expose creation time via lstat and change time via fstat.
            # Compare ctime only between observations from the same API.
            opened = os.fstat(stream.fileno())
            if _identity(opened) != expected:
                raise ValueError("Source file changed before opening.")
            payload = stream.read(initial.st_size + 1)
            final = os.fstat(stream.fileno())
            if (
                len(payload) != initial.st_size
                or _identity(final) != expected
                or final.st_ctime_ns != opened.st_ctime_ns
            ):
                raise ValueError("Source file changed during reading.")
        current = _inspect(path)
        if _identity(current) != expected or current.st_ctime_ns != initial.st_ctime_ns:
            raise ValueError("Source file path changed during reading.")
        return payload
    except OSError as exc:
        raise ValueError(f"Unable to read a local source file (OS error {exc.errno}).") from exc


def _unique(items: list[tuple[str, Any]]) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for key, value in items:
        if key in result:
            raise ValueError("Duplicate JSON object key.")
        result[key] = value
    return result


def _reject_constant(literal: str) -> None:
    raise ValueError(f"Invalid JSON number {literal}.")


def _finite(value: str) -> float:
    number = float(value)
    if not math.isfinite(number):
        raise ValueError("Non-finite JSON number.")
    return number


def parse_json(data: bytes, label: str) -> dict[str, Any]:
    """Decode bounded input as strict UTF-8 JSON with unique keys and finite numbers."""
    try:
        text = data.decode("utf-8")
        quoted = False
        depth = 0
        for token in re.finditer(r'\\.|["{}\[\]]', text):
            char = token.group()
            if char == '"':
                quoted = not quoted
            elif not quoted:
                depth += 1 if char in ("{", "[") else -1
                if depth > 64:
                    raise ValueError("Excessive JSON nesting.")
        result = json.loads(
            text, object_pairs_hook=_unique, parse_constant=_reject_constant, parse_float=_finite
        )
    except (ValueError, RecursionError) as exc:
        raise ValueError(f"Invalid UTF-8 JSON {label}. Check encoding, keys and numbers.") from exc
    if not isinstance(result, dict):
        raise ValueError(f"Expected a JSON object for {label}.")
    return result


def _object(
    value: Any, label: str, keys: str | frozenset[str], optional: frozenset[str] = frozenset()
) -> dict[str, Any]:
    required = frozenset(keys.split()) if isinstance(keys, str) else keys
    if not isinstance(value, dict) or not required <= value.keys() <= required | optional:
        raise ValueError(f"Missing or unexpected fields in {label}.")
    return value


def _list(value: Any, label: str, limit: int) -> list[Any]:
    if not isinstance(value, list) or not 1 <= len(value) <= limit:
        raise ValueError(f"Expected 1 to {limit} entries in {label}.")
    return value


def _text(value: Any, label: str, *, empty: bool = False) -> str:
    if (
        not isinstance(value, str)
        or len(value) > 512
        or (not value and not empty)
        or value != value.strip()
        or not value.isprintable()
    ):
        raise ValueError(f"Expected bounded printable text for {label}.")
    return value


def _integer(value: Any, label: str, *, positive: bool = False) -> int:
    if type(value) is not int or not -(2**63) <= value < 2**64 or (positive and value <= 0):
        raise ValueError(f"Invalid integer for {label}.")
    return value


def _source(record: Any, profile: dict[str, Any]) -> None:
    source = _object(
        record,
        "source",
        "size_bytes origin relative_path publisher title revision role media_type language "
        "rights published authority applicability",
    )
    for field in (
        "publisher",
        "title",
        "revision",
        "rights",
        "language",
        "relative_path",
        "origin",
    ):
        _text(source[field], field)
    if not re.fullmatch(r"SRC-[A-Za-z0-9_-]+", source["origin"]):
        raise ValueError("Expected a controlled archive document identifier.")
    if _integer(source["authority"], "authority") not in {1, 2} or source["role"] not in (
        "primary_spec",
        "sunspec_pics",
    ):
        raise ValueError("A primary device or protocol source is required.")
    if _integer(source["size_bytes"], "source size", positive=True) > _SOURCE_LIMIT:
        raise ValueError("Source exceeds 25 MiB.")
    parts = source["relative_path"].split("/")
    if len(parts) != 3 or parts[0] != "sources":
        raise ValueError("Expected a document under sources/<manufacturer>/.")
    for component in parts:
        _component(component)
    if source["media_type"] != "application/pdf" or not parts[-1].lower().endswith(".pdf"):
        raise ValueError("Reviewed PDF transcription requires a PDF document.")
    if source["published"] is not None:
        raw = _text(source["published"], "publication date")
        try:
            published = date.fromisoformat(raw)
        except ValueError as exc:
            raise ValueError("Expected an ISO publication date.") from exc
        if published.isoformat() != raw:
            raise ValueError("Expected a date in YYYY-MM-DD format.")
    for scope in _list(source["applicability"], "applicability", 64):
        _object(scope, "scope", "manufacturer model hardware firmware options transport")
        for field, value in scope.items():
            if _text(value, field).casefold() in {"unknown", "unresolved", "pending", "?", "*"}:
                raise ValueError(f"Unresolved source scope for {field}.")
        if any(scope[key] != profile[key] for key in ("manufacturer", "model", "transport")):
            raise ValueError("The reviewed source scope does not match the device.")


def _evidence(proof: dict[str, Any], sources: dict[str, Any], expected: set[str]) -> set[str]:
    covered: set[str] = set()
    used: set[str] = set()
    previous: tuple[str, str, int, int, int, str, tuple[str, ...]] | None = None
    for item in _list(proof["evidence"], "evidence", 64):
        ref = _object(item, "evidence", "sha256 revision page sheet table row locator fields")
        digest = _text(ref["sha256"], "evidence SHA-256")
        revision = _text(ref["revision"], "evidence revision")
        if digest not in sources or revision != sources[digest]["revision"]:
            raise ValueError("Evidence must reference the exact source SHA-256 and revision.")
        if ref["sheet"] is not None:
            raise ValueError("A PDF reference cannot name a worksheet.")
        page = _integer(ref["page"], "page", positive=True)
        if page > 10000:
            raise ValueError("Page exceeds the 10000-page intake limit.")
        fields = tuple(
            _text(field, "referenced field") for field in _list(ref["fields"], "fields", 32)
        )
        if fields != tuple(sorted(set(fields))) or not set(fields) <= expected:
            raise ValueError("Evidence field names must be distinct, known and sorted.")
        key = (
            digest,
            revision,
            page,
            _integer(ref["table"], "table", positive=True),
            _integer(ref["row"], "row", positive=True),
            _text(ref["locator"], "locator"),
            fields,
        )
        if previous is not None and key <= previous:
            raise ValueError("Evidence references must be distinct and in canonical order.")
        previous = key
        used.add(digest)
        covered.update(fields)
    if expected != covered:
        raise ValueError(f"Missing evidence for {', '.join(sorted(expected - covered))}.")
    return used


def _point(item: Any, sources: dict[str, Any]) -> set[str]:
    point = _object(item, "point", _POINT_FIELDS, _OPTIONAL)
    for field in ("id", "name", "address", "basis", "kind", "order", "gain", "divisor", "offset"):
        _text(point[field], field)
    for field in ("unit", "tag"):
        _text(point[field], field, empty=True)
    for field in ("scale_ref", "excluded"):
        if field in point:
            _text(point[field], field)
    for field in ("fc", "action", "count", "fixed_value", "exponent"):
        if field in point:
            _integer(point[field], field)
    if point["write_fc"] is not None:
        _integer(point["write_fc"], "write_fc")
    if "enum" in point:
        if not isinstance(point["enum"], dict) or len(point["enum"]) > 1024:
            raise ValueError("Expected a bounded enum object.")
        for name, number in point["enum"].items():
            _text(name, "enum symbol")
            _integer(number, "enum value")
    if not isinstance(point["sentinels"], list) or len(point["sentinels"]) > 64:
        raise ValueError("Invalid sentinel array.")
    for value in point["sentinels"]:
        _text(value, "sentinel")
    proof = _object(
        point["provenance"],
        "provenance",
        "evidence extractor extractor_version method confidence needs_review raw_quote review_ref",
    )
    if proof["needs_review"] is not False or proof["method"] != "reviewed-transcription":
        raise ValueError("Only reviewed transcriptions are eligible for paired approval.")
    for field in ("extractor", "extractor_version", "review_ref"):
        _text(proof[field], field)
    if proof["raw_quote"] is not None:
        _text(proof["raw_quote"], "raw quote")
    expected = set(point) - {"provenance"}
    confidence = _object(proof["confidence"], "confidence", frozenset(expected))
    for field, score in confidence.items():
        if type(score) not in (int, float) or not 0 <= score <= 1 or not math.isfinite(score):
            raise ValueError(f"Missing or invalid confidence for {field}.")
    return _evidence(proof, sources, expected)


def validate_profile(profile: dict[str, Any]) -> None:
    """Revalidate the complete review envelope without accessing the filesystem."""
    _object(profile, "profile", "version manufacturer model category transport sources points")
    if _integer(profile["version"], "version") != 1:
        raise ValueError("Unsupported profile version.")
    for key in ("manufacturer", "model", "category"):
        _text(profile[key], key)
    if profile["transport"] not in ("RTU", "TCP"):
        raise ValueError("Expected RTU or TCP transport.")
    sources = profile["sources"]
    if not isinstance(sources, dict) or not 1 <= len(sources) <= 16:
        raise ValueError("Expected 1 to 16 reviewed sources.")
    for digest, source in sources.items():
        if not isinstance(digest, str) or not _SHA.fullmatch(digest):
            raise ValueError("Invalid source SHA-256.")
        _source(source, profile)
    if sum(s["size_bytes"] for s in sources.values()) > 128 * _MIB:
        raise ValueError("Combined reviewed source size exceeds 128 MiB.")
    used: set[str] = set()
    identifiers: set[str] = set()
    for index, point in enumerate(_list(profile["points"], "points", 50000), 1):
        try:
            used.update(_point(point, sources))
            if point["id"] in identifiers:
                raise ValueError("Duplicate point identifier.")
            identifiers.add(point["id"])
        except ValueError as exc:
            raise ValueError(f"Point {index}. {exc}") from exc
    if used != sources.keys():
        raise ValueError("Every source must contribute evidence.")


def _archive(profile: dict[str, Any], root: Path) -> None:
    manifest = parse_json(
        read_bound(root / "sources" / "MANIFEST.json", 8 * _MIB), "source manifest"
    )
    documents = _list(manifest.get("documents"), "source manifest", 50000)
    for digest, source in profile["sources"].items():
        matches = [
            d
            for d in documents
            if isinstance(d, dict)
            and (
                d.get("sha256") == digest
                or d.get("relative_path") == source["relative_path"]
                or d.get("document_id") == source["origin"]
            )
        ]
        expected = {
            "sha256": digest,
            "relative_path": source["relative_path"],
            "document_id": source["origin"],
            "manufacturer": profile["manufacturer"],
            "file_format": "PDF",
            "document_role": source["role"],
            "size_bytes": source["size_bytes"],
        }
        if (
            len(matches) != 1
            or type(matches[0].get("size_bytes")) is not int
            or any(matches[0].get(k) != v for k, v in expected.items())
        ):
            raise ValueError("Source manifest lacks an unambiguous exact document match.")
        payload = read_bound(root / source["relative_path"], source["size_bytes"])
        if len(payload) != source["size_bytes"] or hashlib.sha256(payload).hexdigest() != digest:
            raise ValueError(f"{source['origin']} source size or SHA-256 mismatch.")
        if not payload.startswith(b"%PDF-") or not payload.rstrip().endswith(b"%%EOF"):
            raise ValueError(f"{source['origin']} has a missing PDF header or trailer.")


def _approved(path: Path, source_root: Path, expected_sha256: str) -> tuple[dict[str, Any], bytes]:
    """Bind the external approval pin, review schema and archived bytes to one profile."""
    if not isinstance(expected_sha256, str) or not _SHA.fullmatch(expected_sha256):
        raise ValueError("Expected a lowercase SHA-256 approval pin.")
    data = read_bound(path, 8 * _MIB)
    if hashlib.sha256(data).hexdigest() != expected_sha256:
        raise ValueError("Profile SHA-256 differs from the approval pin.")
    profile = parse_json(data, "profile")
    validate_profile(profile)
    _archive(profile, source_root)
    return profile, data


def load_profile(path: Path, source_root: Path, expected_sha256: str) -> dict[str, Any]:
    """Load a verified transcription for subsequent domain checks."""
    return _approved(path, source_root, expected_sha256)[0]


def worker_main(args: list[str]) -> int:
    """Stream only the original bytes of the validated, pinned profile to the parent."""
    if len(args) != 3:
        print("Expected a profile, source root and approval SHA-256.", file=sys.stderr)
        return 1
    try:
        _, data = _approved(Path(args[0]), Path(args[1]), args[2])
        if sys.stdout.buffer.write(data) != len(data):
            raise OSError("Incomplete worker output.")
        sys.stdout.buffer.flush()
    except ValueError as exc:
        print(f"Source rejected. {str(exc)[:360]}", file=sys.stderr)
        return 1
    except (OSError, MemoryError):
        print("Source worker I/O or resource failure.", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(worker_main(sys.argv[1:]))
