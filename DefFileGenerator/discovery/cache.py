"""
3-Tier SHA-256 Content-Addressed Cache for Autonomous Modbus Discovery.

Layout under ``cache_dir``:
- Tier 1: ``downloaded/<sha256>/`` -> raw fetched bytes (``payload.bin``) + ``metadata.json``
- Tier 2: ``extracted/<sha256>/`` -> extracted tables + metadata + normalized IR (``extracted.json``)
- Tier 3: ``approved/<sha256>/`` -> validated ``definition.csv``, optional ``definition.ini``,
  ``scorecard.json``, ``evidence_ledger.json``, and ``evidence_report.md``

All writes use atomic staging (``staged_bytes_output`` / ``staged_text_output``) and
enforce explicit entry-count and byte-size upper bounds via LRU eviction.
"""

from __future__ import annotations

import hashlib
import json
import logging
import os
import re
import shutil
import threading
import time
from pathlib import Path
from typing import TYPE_CHECKING, Any

from DefFileGenerator.io_utils import staged_bytes_output, staged_text_output

if TYPE_CHECKING:
    from DefFileGenerator.discovery.document_extractor import ExtractedTable
    from DefFileGenerator.discovery.metadata_detector import DocumentMetadata
    from DefFileGenerator.discovery.models import CanonicalEquipmentModel

logger = logging.getLogger(__name__)

_SHA256_RE = re.compile(r"^[0-9a-fA-F]{64}$")
TIER_DOWNLOADED = "downloaded"
TIER_EXTRACTED = "extracted"
TIER_APPROVED = "approved"
ALL_TIERS: tuple[str, ...] = (TIER_DOWNLOADED, TIER_EXTRACTED, TIER_APPROVED)

DEFAULT_MAX_ENTRIES_PER_TIER = 128
DEFAULT_MAX_TOTAL_BYTES = 256 * 1024 * 1024  # 256 MiB
DEFAULT_MAX_ENTRY_BYTES = 32 * 1024 * 1024  # 32 MiB


def validate_sha256_key(sha256: str) -> str:
    """Validate and normalize a 64-hex-character SHA-256 cache key."""
    cleaned = sha256.strip().lower()
    if not _SHA256_RE.fullmatch(cleaned):
        raise ValueError(f"Invalid SHA-256 cache key: {sha256!r}")
    return cleaned


def _dir_size_bytes(path: Path) -> int:
    total = 0
    if not path.is_dir():
        return 0
    for dirpath, _dirs, files in os.walk(path):
        for fname in files:
            fpath = Path(dirpath) / fname
            try:
                total += fpath.stat().st_size
            except OSError:
                continue
    return total


def _touch_entry(entry_dir: Path) -> None:
    """Update directory mtime for deterministic LRU eviction ordering."""
    try:
        now = time.time()
        os.utime(entry_dir, (now, now))
    except OSError:
        pass


class DiscoveryCache:
    """Bounded 3-tier SHA-256 content-addressed disk cache."""

    def __init__(
        self,
        cache_dir: Path | str,
        *,
        max_entries_per_tier: int = DEFAULT_MAX_ENTRIES_PER_TIER,
        max_total_bytes: int = DEFAULT_MAX_TOTAL_BYTES,
        max_entry_bytes: int = DEFAULT_MAX_ENTRY_BYTES,
    ) -> None:
        if max_entries_per_tier <= 0 or max_total_bytes <= 0 or max_entry_bytes <= 0:
            raise ValueError("Cache bounds must be strictly positive.")
        self.cache_dir = Path(cache_dir).resolve()
        self.max_entries_per_tier = max_entries_per_tier
        self.max_total_bytes = max_total_bytes
        self.max_entry_bytes = max_entry_bytes
        self._lock = threading.RLock()
        for tier in ALL_TIERS:
            (self.cache_dir / tier).mkdir(parents=True, exist_ok=True)

    def _entry_dir(self, tier: str, sha256: str) -> Path:
        if tier not in ALL_TIERS:
            raise ValueError(f"Unknown cache tier: {tier!r}")
        key = validate_sha256_key(sha256)
        tier_root = (self.cache_dir / tier).resolve()
        target = (tier_root / key).resolve()
        if not target.is_relative_to(tier_root):
            raise ValueError(f"Cache path traversal blocked for key {sha256!r}")
        return target

    def _write_json_atomic(self, destination: Path, payload: dict[str, Any]) -> None:
        serialized = json.dumps(payload, indent=2, sort_keys=True, ensure_ascii=False)
        with staged_text_output(destination, encoding="utf-8") as fp:
            fp.write(serialized)

    def _enforce_bounds(self, *, protected: set[Path] | None = None) -> None:
        protected_resolved = {p.resolve() for p in (protected or set())}

        # 1. Per-tier entry-count eviction (LRU)
        for tier in ALL_TIERS:
            tier_root = self.cache_dir / tier
            if not tier_root.is_dir():
                continue
            entries = [p for p in tier_root.iterdir() if p.is_dir()]
            if len(entries) <= self.max_entries_per_tier:
                continue
            entries.sort(key=lambda p: (p.stat().st_mtime_ns, p.name))
            excess = len(entries) - self.max_entries_per_tier
            for candidate in entries:
                if excess <= 0:
                    break
                if candidate.resolve() in protected_resolved:
                    continue
                shutil.rmtree(candidate, ignore_errors=True)
                excess -= 1

        # 2. Global byte-size eviction (LRU across all tiers)
        all_entries: list[tuple[int, str, Path, int]] = []
        total_bytes = 0
        for tier in ALL_TIERS:
            tier_root = self.cache_dir / tier
            if not tier_root.is_dir():
                continue
            for entry in tier_root.iterdir():
                if not entry.is_dir():
                    continue
                try:
                    mtime = entry.stat().st_mtime_ns
                except OSError:
                    continue
                size = _dir_size_bytes(entry)
                total_bytes += size
                all_entries.append((mtime, entry.name, entry, size))

        if total_bytes <= self.max_total_bytes:
            return

        all_entries.sort(key=lambda item: (item[0], item[1]))
        for _mtime, _name, entry, size in all_entries:
            if total_bytes <= self.max_total_bytes:
                break
            if entry.resolve() in protected_resolved:
                continue
            shutil.rmtree(entry, ignore_errors=True)
            total_bytes -= size

    # ------------------------------------------------------------------
    # Tier 1: downloaded/<sha256>
    # ------------------------------------------------------------------

    def has_downloaded(self, sha256: str) -> bool:
        with self._lock:
            entry = self._entry_dir(TIER_DOWNLOADED, sha256)
            return (entry / "payload.bin").is_file() and (entry / "metadata.json").is_file()

    def put_downloaded(
        self,
        sha256: str,
        raw_bytes: bytes,
        metadata: dict[str, Any] | None = None,
    ) -> Path | None:
        key = validate_sha256_key(sha256)
        actual_sha = hashlib.sha256(raw_bytes).hexdigest()
        if actual_sha != key:
            raise ValueError(
                f"SHA-256 mismatch when storing downloaded payload: expected {key}, got {actual_sha}"
            )
        if len(raw_bytes) > self.max_entry_bytes or len(raw_bytes) > self.max_total_bytes:
            logger.warning(
                "Skipping Tier 1 cache write for %s: payload %d bytes exceeds cache budget",
                key,
                len(raw_bytes),
            )
            return None

        with self._lock:
            entry = self._entry_dir(TIER_DOWNLOADED, key)
            entry.mkdir(parents=True, exist_ok=True)
            with staged_bytes_output(entry / "payload.bin") as fp:
                fp.write(raw_bytes)
            meta_payload = dict(metadata or {})
            meta_payload["sha256"] = key
            meta_payload["byte_size"] = len(raw_bytes)
            self._write_json_atomic(entry / "metadata.json", meta_payload)
            _touch_entry(entry)
            self._enforce_bounds(protected={entry})
            return entry

    def get_downloaded(self, sha256: str) -> tuple[bytes, dict[str, Any]] | None:
        key = validate_sha256_key(sha256)
        with self._lock:
            entry = self._entry_dir(TIER_DOWNLOADED, key)
            payload_path = entry / "payload.bin"
            meta_path = entry / "metadata.json"
            if not payload_path.is_file() or not meta_path.is_file():
                return None
            try:
                raw_bytes = payload_path.read_bytes()
                if hashlib.sha256(raw_bytes).hexdigest() != key:
                    logger.warning("Corrupt Tier 1 cache entry %s evicted", key)
                    shutil.rmtree(entry, ignore_errors=True)
                    return None
                metadata = json.loads(meta_path.read_text(encoding="utf-8"))
                if not isinstance(metadata, dict):
                    return None
                _touch_entry(entry)
                return raw_bytes, metadata
            except (OSError, ValueError) as exc:
                logger.warning("Failed reading Tier 1 cache entry %s: %s", key, exc)
                return None

    # ------------------------------------------------------------------
    # Tier 2: extracted/<sha256>
    # ------------------------------------------------------------------

    def has_extracted(self, sha256: str) -> bool:
        with self._lock:
            entry = self._entry_dir(TIER_EXTRACTED, sha256)
            return (entry / "extracted.json").is_file()

    def put_extracted(
        self,
        sha256: str,
        tables: list[ExtractedTable],
        metadata: DocumentMetadata | None = None,
        canonical_model: CanonicalEquipmentModel | None = None,
        *,
        extract_filename: str = "",
        enable_ocr: bool = False,
        identity_key: str = "",
    ) -> Path | None:
        key = validate_sha256_key(sha256)
        payload: dict[str, Any] = {
            "sha256": key,
            "extract_filename": extract_filename,
            "enable_ocr": enable_ocr,
            "identity_key": identity_key,
            "tables": [t.model_dump() for t in tables],
            "metadata": metadata.model_dump() if metadata is not None else None,
            "canonical_model": canonical_model.model_dump()
            if canonical_model is not None
            else None,
        }
        serialized = json.dumps(payload, indent=2, sort_keys=True, ensure_ascii=False)
        if len(serialized.encode("utf-8")) > min(self.max_entry_bytes, self.max_total_bytes):
            return None

        with self._lock:
            entry = self._entry_dir(TIER_EXTRACTED, key)
            entry.mkdir(parents=True, exist_ok=True)
            with staged_text_output(entry / "extracted.json", encoding="utf-8") as fp:
                fp.write(serialized)
            _touch_entry(entry)
            self._enforce_bounds(protected={entry})
            return entry

    def get_extracted(
        self,
        sha256: str,
        *,
        enable_ocr: bool | None = None,
        extract_filename: str | None = None,
        identity_key: str | None = None,
    ) -> dict[str, Any] | None:
        key = validate_sha256_key(sha256)
        with self._lock:
            entry = self._entry_dir(TIER_EXTRACTED, key)
            json_path = entry / "extracted.json"
            if not json_path.is_file():
                return None
            try:
                raw = json.loads(json_path.read_text(encoding="utf-8"))
                if not isinstance(raw, dict):
                    return None
                if enable_ocr is not None and bool(raw.get("enable_ocr")) != bool(enable_ocr):
                    return None
                if extract_filename is not None and raw.get("extract_filename") != extract_filename:
                    return None
                from DefFileGenerator.discovery.document_extractor import ExtractedTable
                from DefFileGenerator.discovery.metadata_detector import DocumentMetadata
                from DefFileGenerator.discovery.models import CanonicalEquipmentModel

                tables = [ExtractedTable.model_validate(t) for t in raw.get("tables", [])]
                meta_raw = raw.get("metadata")
                doc_meta = DocumentMetadata.model_validate(meta_raw) if meta_raw else None
                model_raw = raw.get("canonical_model")
                canonical_model: CanonicalEquipmentModel | None = None
                if model_raw and (identity_key is None or raw.get("identity_key") == identity_key):
                    canonical_model = CanonicalEquipmentModel.model_validate(model_raw)
                _touch_entry(entry)
                return {
                    "tables": tables,
                    "metadata": doc_meta,
                    "canonical_model": canonical_model,
                    "identity_key": raw.get("identity_key", ""),
                }
            except (OSError, ValueError) as exc:
                logger.warning("Failed reading Tier 2 cache entry %s: %s", key, exc)
                return None

    # ------------------------------------------------------------------
    # Tier 3: approved/<sha256>
    # ------------------------------------------------------------------

    def has_approved(self, sha256: str) -> bool:
        with self._lock:
            entry = self._entry_dir(TIER_APPROVED, sha256)
            return (entry / "definition.csv").is_file() and (
                entry / "evidence_ledger.json"
            ).is_file()

    def put_approved(
        self,
        sha256: str,
        csv_content: str,
        *,
        ini_content: str | None = None,
        scorecard: dict[str, Any] | None = None,
        evidence_ledger: dict[str, Any] | None = None,
        evidence_report: str | None = None,
        identity_key: str = "",
        enable_ocr: bool = False,
    ) -> Path | None:
        key = validate_sha256_key(sha256)
        estimated = (
            len(csv_content.encode("utf-8"))
            + len((ini_content or "").encode("utf-8"))
            + len((evidence_report or "").encode("utf-8"))
        )
        if estimated > min(self.max_entry_bytes, self.max_total_bytes):
            return None

        with self._lock:
            entry = self._entry_dir(TIER_APPROVED, key)
            entry.mkdir(parents=True, exist_ok=True)
            with staged_text_output(entry / "definition.csv", encoding="utf-8") as fp:
                fp.write(csv_content)
            if ini_content is not None:
                with staged_text_output(entry / "definition.ini", encoding="utf-8") as fp:
                    fp.write(ini_content)
            if evidence_report is not None:
                with staged_text_output(entry / "evidence_report.md", encoding="utf-8") as fp:
                    fp.write(evidence_report)
            self._write_json_atomic(entry / "scorecard.json", dict(scorecard or {}))
            ledger_payload = dict(evidence_ledger or {})
            ledger_payload["sha256"] = key
            ledger_payload["identity_key"] = identity_key
            ledger_payload["enable_ocr"] = enable_ocr
            self._write_json_atomic(entry / "evidence_ledger.json", ledger_payload)
            _touch_entry(entry)
            self._enforce_bounds(protected={entry})
            return entry

    def get_approved(
        self,
        sha256: str,
        *,
        identity_key: str | None = None,
        enable_ocr: bool | None = None,
    ) -> dict[str, Any] | None:
        key = validate_sha256_key(sha256)
        with self._lock:
            entry = self._entry_dir(TIER_APPROVED, key)
            csv_path = entry / "definition.csv"
            ledger_path = entry / "evidence_ledger.json"
            if not csv_path.is_file() or not ledger_path.is_file():
                return None
            try:
                ledger = json.loads(ledger_path.read_text(encoding="utf-8"))
                if not isinstance(ledger, dict):
                    return None
                if identity_key is not None and ledger.get("identity_key") != identity_key:
                    return None
                if enable_ocr is not None and bool(ledger.get("enable_ocr")) != bool(enable_ocr):
                    return None
                csv_content = csv_path.read_bytes().decode("utf-8")
                ini_path = entry / "definition.ini"
                ini_content = ini_path.read_bytes().decode("utf-8") if ini_path.is_file() else None
                rep_path = entry / "evidence_report.md"
                evidence_report = (
                    rep_path.read_bytes().decode("utf-8") if rep_path.is_file() else None
                )
                score_path = entry / "scorecard.json"
                scorecard = (
                    json.loads(score_path.read_text(encoding="utf-8"))
                    if score_path.is_file()
                    else {}
                )
                _touch_entry(entry)
                return {
                    "csv_content": csv_content,
                    "ini_content": ini_content,
                    "scorecard": scorecard,
                    "evidence_ledger": ledger,
                    "evidence_report": evidence_report,
                }
            except (OSError, ValueError) as exc:
                logger.warning("Failed reading Tier 3 cache entry %s: %s", key, exc)
                return None

    # ------------------------------------------------------------------
    # Diagnostics & Management
    # ------------------------------------------------------------------

    def stats(self) -> dict[str, Any]:
        with self._lock:
            tiers: dict[str, dict[str, int]] = {}
            total_entries = 0
            total_bytes = 0
            for tier in ALL_TIERS:
                tier_root = self.cache_dir / tier
                entries = (
                    [p for p in tier_root.iterdir() if p.is_dir()] if tier_root.is_dir() else []
                )
                tier_bytes = sum(_dir_size_bytes(p) for p in entries)
                tiers[tier] = {"entries": len(entries), "bytes": tier_bytes}
                total_entries += len(entries)
                total_bytes += tier_bytes
            return {
                "cache_dir": str(self.cache_dir),
                "total_entries": total_entries,
                "total_bytes": total_bytes,
                "max_entries_per_tier": self.max_entries_per_tier,
                "max_total_bytes": self.max_total_bytes,
                "tiers": tiers,
            }

    def clear(self) -> None:
        with self._lock:
            for tier in ALL_TIERS:
                tier_root = self.cache_dir / tier
                if tier_root.is_dir():
                    shutil.rmtree(tier_root, ignore_errors=True)
                tier_root.mkdir(parents=True, exist_ok=True)
