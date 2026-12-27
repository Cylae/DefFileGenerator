"""Canonical catalog search, provenance, verification, and INI regeneration service.

Shared single source of truth used by both the CLI (`deffilegen catalog`) and
Web Studio API (`/api/catalog/*`) to query, audit, and synchronize WebdynSunPM
(`.csv`) and WebdynSun Classic (`.ini`) production definition catalogs.
"""

from __future__ import annotations

import csv
import hashlib
import json
import os
import re
import threading
from collections import OrderedDict
from collections.abc import Mapping
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import iter_definition_csvs
from DefFileGenerator.production_governor import (
    VALID_PREFIXES,
    _verify_file_pillars_core,
    verify_file_pillars,
)
from DefFileGenerator.webdynsun_ini import (
    _verify_ini_content,
    convert_sunpm_csv_to_webdynsun_ini,
    render_webdynsun_ini_from_rows,
    verify_webdynsun_ini,
)

_ORIG_ITER_DEFINITION_CSVS = iter_definition_csvs
_ORIG_VERIFY_FILE_PILLARS = verify_file_pillars
_ORIG_VERIFY_WEBDYNSUN_INI = verify_webdynsun_ini
_ORIG_RENDER_INI_FROM_ROWS = render_webdynsun_ini_from_rows

_VERIFY_CACHE_MAX = 4096
_VERIFY_CACHE_LOCK = threading.Lock()
# Key: (csv_abs, csv_dev, csv_ino, csv_mtime_ns, csv_size, ini_abs, ini_dev, ini_ino, ini_mtime_ns, ini_size, strict_crlf, check_ini_parity)
_VERIFY_FILE_CACHE: OrderedDict[
    tuple[Any, ...],
    tuple[bool, int, int, int, tuple[str, ...], tuple[str, ...]],
] = OrderedDict()


def clear_catalog_verify_cache() -> None:
    """Clear the stat-keyed catalog verification cache."""
    with _VERIFY_CACHE_LOCK:
        _VERIFY_FILE_CACHE.clear()


def _fast_iter_definition_csvs(root: Path) -> list[Path]:
    """Parallel os.scandir CSV discovery matching iter_definition_csvs(root) order and safety."""
    if iter_definition_csvs is not _ORIG_ITER_DEFINITION_CSVS:
        return iter_definition_csvs(root)
    if not root.is_dir():
        return []
    root_resolved = root.resolve()

    def _scan_dir(start: Path) -> list[Path]:
        found: list[Path] = []
        stack: list[Path] = [start]
        while stack:
            current = stack.pop()
            try:
                with os.scandir(current) as it:
                    for entry in it:
                        name = entry.name
                        if name == "sources":
                            continue
                        try:
                            if name.lower().endswith(".csv"):
                                if entry.is_symlink():
                                    cand = Path(entry.path)
                                    if cand.is_file() and cand.resolve().is_relative_to(root_resolved):
                                        found.append(cand)
                                elif entry.is_file(follow_symlinks=False):
                                    found.append(Path(entry.path))
                            elif entry.is_dir(follow_symlinks=False):
                                stack.append(Path(entry.path))
                            elif entry.is_symlink():
                                cand = Path(entry.path)
                                if cand.is_dir() and cand.resolve().is_relative_to(root_resolved):
                                    stack.append(cand)
                        except OSError:
                            continue
            except OSError:
                continue
        return found

    top_dirs: list[Path] = []
    results: list[Path] = []
    try:
        with os.scandir(root) as it:
            for entry in it:
                if entry.name == "sources":
                    continue
                try:
                    if entry.is_dir(follow_symlinks=False):
                        top_dirs.append(Path(entry.path))
                    elif entry.is_symlink():
                        cand = Path(entry.path)
                        if (
                            entry.name.lower().endswith(".csv")
                            and cand.is_file()
                            and cand.resolve().is_relative_to(root_resolved)
                        ):
                            results.append(cand)
                        elif cand.is_dir() and cand.resolve().is_relative_to(root_resolved):
                            top_dirs.append(cand)
                    elif entry.name.lower().endswith(".csv") and entry.is_file(
                        follow_symlinks=False
                    ):
                        results.append(Path(entry.path))
                except OSError:
                    continue
    except OSError:
        return []

    if len(top_dirs) >= 4:
        with ThreadPoolExecutor(max_workers=min(8, len(top_dirs))) as ex:
            for sub in ex.map(_scan_dir, top_dirs):
                results.extend(sub)
    else:
        for td in top_dirs:
            results.extend(_scan_dir(td))

    results.sort(key=lambda p: p.as_posix())
    return results

CATEGORY_BY_PREFIX: dict[str, str] = {
    "INV": "Inverter",
    "MET": "Meter",
    "SEN": "Sensor",
    "BAT": "Battery",
    "COM": "Communication",
    "OTH": "Other",
}

_NORM_RE = re.compile(r"[^a-z0-9]+")
_MAX_MANIFEST_BYTES = 16 * 1024 * 1024  # 16 MiB safety cap

LEGACY_RANGE_ALIASES: dict[str, dict[str, Any]] = {
    "Alan/india_Alan": {
        "canonical_label": "Alan India Site Profile",
        "alias_kind": "site_specific",
        "search_terms": ["alan", "india", "legacy"],
    },
    "AnswerDrives/2009_WebdynSunPM": {
        "canonical_label": "AnswerDrives Inverter (2009 WebdynSunPM)",
        "alias_kind": "legacy_year",
        "search_terms": ["answerdrives", "2009", "webdynsunpm", "inverter"],
    },
    "Delta/1043_Ur": {
        "canonical_label": "Delta Inverter (Site 1043_Ur)",
        "alias_kind": "site_specific",
        "search_terms": ["delta", "1043", "site"],
    },
    "Delta/2962CASTELSOLTISNERATPM_Delta": {
        "canonical_label": "Delta Inverter (Site 2962 Castelsoltisnerat)",
        "alias_kind": "site_specific",
        "search_terms": ["delta", "2962", "site"],
    },
    "Delta/6409FORSANS_SunSpec": {
        "canonical_label": "Delta SunSpec Inverter (Site 6409 Forsans)",
        "alias_kind": "site_specific",
        "search_terms": ["delta", "6409", "forsans", "sunspec"],
    },
    "Delta/866LABATJ173PM_Delta": {
        "canonical_label": "Delta Inverter (Site 866 Labat J173)",
        "alias_kind": "site_specific",
        "search_terms": ["delta", "866", "labat", "site"],
    },
    "Delta/MARKET_SunSpec": {
        "canonical_label": "Delta SunSpec Inverter (Market Profile)",
        "alias_kind": "site_specific",
        "search_terms": ["delta", "market", "sunspec"],
    },
    "Deye/GENERICreg-1": {
        "canonical_label": "Deye Inverter (Legacy Reg-1 Baseline)",
        "alias_kind": "legacy_variant",
        "search_terms": ["deye", "generic", "legacy"],
    },
    "Deye/GENERICreg1": {
        "canonical_label": "Deye Inverter (Legacy Reg+1 Baseline)",
        "alias_kind": "legacy_variant",
        "search_terms": ["deye", "generic", "legacy"],
    },
    "Generic/Generic": {
        "canonical_label": "Generic SunSpec / Modbus Inverter Baseline",
        "alias_kind": "generic_baseline",
        "search_terms": ["generic", "inverter", "baseline"],
    },
    "Generic/One": {
        "canonical_label": "Generic Modbus Profile (One)",
        "alias_kind": "generic_baseline",
        "search_terms": ["generic", "one", "legacy"],
    },
    "Generic/modbus_meter": {
        "canonical_label": "Generic Modbus Energy Meter Baseline",
        "alias_kind": "generic_baseline",
        "search_terms": ["generic", "meter", "baseline"],
    },
    "Generic/star": {
        "canonical_label": "Generic Modbus Profile (Star)",
        "alias_kind": "generic_baseline",
        "search_terms": ["generic", "star", "legacy"],
    },
    "Growatt/W_Growatt": {
        "canonical_label": "Growatt Inverter (Legacy Webdyn Baseline)",
        "alias_kind": "legacy_variant",
        "search_terms": ["growatt", "webdyn", "legacy"],
    },
    "Huawei/364233-A_noBF": {
        "canonical_label": "Huawei SUN2000 364233-A (No Bitfield Variant)",
        "alias_kind": "legacy_variant",
        "search_terms": ["huawei", "364233-a", "nobf"],
    },
    "Huawei/Work": {
        "canonical_label": "Huawei Legacy Work Profile",
        "alias_kind": "legacy_variant",
        "search_terms": ["huawei", "work", "legacy"],
    },
    "Kaco/95308-LOGNON_SunSpec": {
        "canonical_label": "Kaco SunSpec Inverter (Site 95308 Lognon)",
        "alias_kind": "site_specific",
        "search_terms": ["kaco", "95308", "lognon", "sunspec"],
    },
    "Kaco/97636-CARTOUX_SunSpec": {
        "canonical_label": "Kaco SunSpec Inverter (Site 97636 Cartoux)",
        "alias_kind": "site_specific",
        "search_terms": ["kaco", "97636", "cartoux", "sunspec"],
    },
    "Kaco/CHAZE_SunSpec": {
        "canonical_label": "Kaco SunSpec Inverter (Site Chaze)",
        "alias_kind": "site_specific",
        "search_terms": ["kaco", "chaze", "sunspec"],
    },
    "Kaco/CHRISTIAENS_SunSpec": {
        "canonical_label": "Kaco SunSpec Inverter (Site Christiaens)",
        "alias_kind": "site_specific",
        "search_terms": ["kaco", "christiaens", "sunspec"],
    },
    "Kaco/GOUSSARD_SunSpec": {
        "canonical_label": "Kaco SunSpec Inverter (Site Goussard)",
        "alias_kind": "site_specific",
        "search_terms": ["kaco", "goussard", "sunspec"],
    },
    "Kaco/MOURLON_SunSpec": {
        "canonical_label": "Kaco SunSpec Inverter (Site Mourlon)",
        "alias_kind": "site_specific",
        "search_terms": ["kaco", "mourlon", "sunspec"],
    },
    "Lettel/W_Lettel": {
        "canonical_label": "Lettel Meter (Legacy Webdyn Baseline)",
        "alias_kind": "legacy_variant",
        "search_terms": ["lettel", "webdyn", "legacy"],
    },
    "SLEnergy/Work": {
        "canonical_label": "SLEnergy Legacy Work Profile",
        "alias_kind": "legacy_variant",
        "search_terms": ["slenergy", "work", "legacy"],
    },
    "Schneider/new": {
        "canonical_label": "Schneider Meter (Legacy New Profile)",
        "alias_kind": "legacy_tag",
        "search_terms": ["schneider", "meter", "legacy"],
    },
    "Sineng/central_New": {
        "canonical_label": "Sineng Central Inverter (Legacy New Profile)",
        "alias_kind": "legacy_tag",
        "search_terms": ["sineng", "central", "legacy"],
    },
    "SolarEdge/FromIndia": {
        "canonical_label": "SolarEdge Inverter (India Site Profile)",
        "alias_kind": "site_specific",
        "search_terms": ["solaredge", "india", "site"],
    },
    "Waaree/new": {
        "canonical_label": "Waaree Inverter (Legacy New Profile)",
        "alias_kind": "legacy_tag",
        "search_terms": ["waaree", "inverter", "legacy"],
    },
}

_LEGACY_ALIASES_CF: dict[str, tuple[str, dict[str, Any]]] = {
    k.casefold(): (k, v) for k, v in LEGACY_RANGE_ALIASES.items()
}


def resolve_legacy_range_alias(
    manufacturer: str,
    range_name: str,
    category: str = "",
) -> dict[str, Any] | None:
    """Resolve backward-compatible display/search metadata for site-specific or legacy ranges."""
    mfg = manufacturer.strip()
    rng = range_name.strip()
    if not mfg or not rng:
        return None
    direct_key = f"{mfg}/{rng}"
    hit = _LEGACY_ALIASES_CF.get(direct_key.casefold())
    if hit is not None:
        canon_key, meta = hit
        return {
            "key": canon_key,
            "manufacturer": mfg,
            "legacy_range": rng,
            "canonical_label": meta["canonical_label"],
            "alias_kind": meta["alias_kind"],
            "search_terms": list(meta["search_terms"]),
        }
    if rng.casefold() == "generic":
        cat_label = category.strip() or "Device"
        return {
            "key": direct_key,
            "manufacturer": mfg,
            "legacy_range": rng,
            "canonical_label": f"{mfg} {cat_label} (Generic Baseline)",
            "alias_kind": "generic_baseline",
            "search_terms": [mfg.casefold(), cat_label.casefold(), "generic", "baseline"],
        }
    return None


def _normalize_key(text: str) -> str:
    return _NORM_RE.sub("", text.strip().casefold())


def _companion(csv_path: Path) -> tuple[Path, str | None]:
    """Resolve legacy layouts or a hash-pinned, read-only supplementary mapping."""
    folder = csv_path.parent
    if folder.name.casefold() == "webdynsunpm":
        return folder.parent / "WebdynSun" / f"{csv_path.stem}.ini", None
    index = folder / "definitions.index.json"
    if not index.exists() and not index.is_symlink():
        return csv_path.with_suffix(".ini"), None
    if index.is_symlink() or not index.is_file() or index.stat().st_size > _MAX_MANIFEST_BYTES:
        raise ValueError("Invalid catalog index")
    try:
        payload = json.loads(index.read_bytes())
    except (ValueError, RecursionError) as exc:
        raise ValueError("Unreadable catalog index") from exc
    if not isinstance(payload, dict) or not isinstance(payload.get("models"), list):
        raise ValueError("Invalid model list")
    source = payload.get("source")
    if not isinstance(source, str) or not re.fullmatch(r"https://[A-Za-z0-9.-]+/[^\s]+", source):
        raise ValueError("Invalid source URL")
    matches = [
        item["files"]
        for item in payload["models"]
        if isinstance(item, dict)
        and isinstance(item.get("files"), dict)
        and csv_path.name in item["files"]
    ]
    if len(matches) != 1 or len(matches[0]) != 2:
        raise ValueError("Missing or ambiguous indexed pair")
    files = matches[0]
    name = next(key for key in files if key != csv_path.name)
    if not re.fullmatch(r"(?:SEN|MET|INV|BAT|COM|OTH)_[A-Za-z0-9_.-]+[.]ini", name):
        raise ValueError("Invalid indexed INI filename")
    ini = folder / name
    for path in (csv_path, ini):
        if path.is_symlink() or not path.is_file() or path.resolve().parent != folder.resolve():
            raise ValueError(f"Missing or unsafe indexed file: {path.name}")
        with path.open("rb") as stream:
            if hashlib.file_digest(stream, "sha256").hexdigest() != files[path.name]:
                raise ValueError(f"Indexed digest mismatch: {path.name}")
    return ini, source


def resolve_companion_ini_path(csv_path: Path) -> Path:
    """Resolve the paired WebdynSun Classic definition."""
    return _companion(csv_path)[0]


def _read_csv_header_and_count(csv_path: Path) -> tuple[list[str], int]:
    """Return (header_row, data_row_count) for a definition CSV without loading all rows."""
    try:
        with csv_path.open("r", encoding="utf-8-sig", errors="replace", newline="") as handle:
            reader = csv.reader(handle, delimiter=";")
            header = next(reader, None)
            if not header:
                return [], 0
            count = sum(1 for row in reader if any(cell.strip() for cell in row))
            return header, count
    except OSError:
        return [], 0


def _infer_entry_metadata(csv_path: Path, catalog_dir: Path) -> tuple[str, str, str, str, int]:
    """Infer (prefix, category, manufacturer, model, register_count) from CSV header & path."""
    header, reg_count = _read_csv_header_and_count(csv_path)
    parts = csv_path.stem.split("_")
    prefix = parts[0].upper() if parts and parts[0].upper() in VALID_PREFIXES else "OTH"
    category = CATEGORY_BY_PREFIX.get(prefix, "Other")

    manufacturer = header[2].strip() if len(header) > 2 and header[2].strip() else ""
    model = header[3].strip() if len(header) > 3 and header[3].strip() else ""
    header_cat = header[1].strip() if len(header) > 1 and header[1].strip() else ""
    if header_cat:
        category = header_cat

    if not manufacturer:
        try:
            rel_parts = csv_path.relative_to(catalog_dir).parts
            if len(rel_parts) >= 2:
                manufacturer = rel_parts[0]
        except ValueError:
            pass
    if not manufacturer and len(parts) >= 2:
        manufacturer = parts[1]
    if not manufacturer:
        manufacturer = "Unknown"

    if not model:
        if len(parts) >= 3:
            model = "_".join(parts[2:])
        else:
            model = csv_path.stem

    return prefix, category, manufacturer, model, reg_count


def load_sources_index_with_roles(
    sources_dir: Path | None,
) -> tuple[dict[str, tuple[str, ...]], dict[str, tuple[str, ...]], dict[str, str]]:
    """Load archived source mappings and document roles from `sources/MANIFEST.json`.

    Returns ``(by_definition_filename, by_manufacturer_key, role_by_relative_path)``.
    """
    if sources_dir is None:
        return {}, {}, {}
    manifest_path = sources_dir / "MANIFEST.json"
    if not manifest_path.is_file():
        return {}, {}, {}
    try:
        if manifest_path.stat().st_size > _MAX_MANIFEST_BYTES:
            return {}, {}, {}
        payload = json.loads(manifest_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}, {}, {}

    by_def: dict[str, list[str]] = {}
    by_mfg: dict[str, list[str]] = {}
    role_by_path: dict[str, str] = {}
    if isinstance(payload, dict):
        for list_key in ("documents", "files"):
            entries = payload.get(list_key)
            if not isinstance(entries, list):
                continue
            for item in entries:
                if not isinstance(item, dict):
                    continue
                mfg = str(item.get("manufacturer", "")).strip()
                rel_path = str(item.get("relative_path") or item.get("path") or "").strip()
                if not rel_path:
                    continue
                doc_role = str(item.get("document_role") or "").strip()
                if doc_role:
                    role_by_path[rel_path] = doc_role
                if not mfg and "/" in rel_path:
                    parts = rel_path.split("/")
                    mfg = (
                        parts[1]
                        if parts[0].casefold() == "sources" and len(parts) > 1
                        else parts[0]
                    )
                key = _normalize_key(mfg)
                if key:
                    by_mfg.setdefault(key, []).append(rel_path)
                defs_gen = item.get("definitions_generated")
                if isinstance(defs_gen, list):
                    for def_name in defs_gen:
                        if isinstance(def_name, str) and def_name.strip():
                            by_def.setdefault(def_name.strip().casefold(), []).append(rel_path)

    return (
        {key: tuple(sorted(set(paths))) for key, paths in by_def.items()},
        {key: tuple(sorted(set(paths))) for key, paths in by_mfg.items()},
        role_by_path,
    )


def classify_source_provenance(
    source_documents: tuple[str, ...] | list[str],
    role_by_path: Mapping[str, str],
) -> str:
    """Classify provenance status into verified_primary, sunspec_pics, datasheet_reference, or legacy_unlinked."""
    if not source_documents:
        return "legacy_unlinked"
    roles = {role_by_path.get(doc, "") for doc in source_documents}
    if "primary_spec" in roles or "telemetry" in roles:
        return "verified_primary"
    if "sunspec_pics" in roles:
        return "sunspec_pics"
    if "datasheet_reference" in roles:
        return "datasheet_reference"
    return "verified_primary"


def load_sources_index(
    sources_dir: Path | None,
) -> tuple[dict[str, tuple[str, ...]], dict[str, tuple[str, ...]]]:
    """Load archived official source mappings from `sources/MANIFEST.json`.

    Returns ``(by_definition_filename, by_manufacturer_key)``.
    """
    by_def, by_mfg, _roles = load_sources_index_with_roles(sources_dir)
    return by_def, by_mfg


def load_sources_by_manufacturer(sources_dir: Path | None) -> dict[str, tuple[str, ...]]:
    """Load archived official manufacturer source paths from `sources/MANIFEST.json`."""
    _by_def, by_mfg = load_sources_index(sources_dir)
    return by_mfg


def _expected_ini_bytes(csv_path: Path) -> tuple[bytes | None, list[str]]:
    """Render deterministic expected WebdynSun Classic INI bytes for *csv_path*."""
    try:
        with csv_path.open("r", encoding="utf-8-sig", newline="") as handle:
            reader = csv.reader(handle, delimiter=";", strict=True)
            header = next(reader, None)
            if header is None or len(header) != 11 or not Generator.valid_definition_header(header):
                return None, [f"Invalid 11-column header in {csv_path.name}"]
            data_rows = [row for row in reader if any(cell.strip() for cell in row)]
    except (OSError, csv.Error) as exc:
        return None, [f"Cannot parse {csv_path.name}: {exc}"]

    if not data_rows:
        return None, [f"No register rows in {csv_path.name}"]

    try:
        content, _skipped = render_webdynsun_ini_from_rows(data_rows, split_64bit=False)
    except Exception as exc:
        return None, [f"INI render failed for {csv_path.name}: {exc}"]

    return content.encode("utf-8"), []


@dataclass(frozen=True)
class CatalogEntry:
    manufacturer: str
    model: str
    prefix: str
    category: str
    filename: str
    relative_path: str
    ini_relative_path: str | None
    has_ini: bool
    registers: int
    size_kb: float
    source_documents: tuple[str, ...] = ()
    provenance_status: str = "legacy_unlinked"
    display_label: str | None = None
    legacy_alias: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "manufacturer": self.manufacturer,
            "model": self.model,
            "prefix": self.prefix,
            "category": self.category,
            "filename": self.filename,
            "relative_path": self.relative_path,
            "ini_relative_path": self.ini_relative_path,
            "has_ini": self.has_ini,
            "registers": self.registers,
            "size_kb": self.size_kb,
            "source_documents": list(self.source_documents),
            "provenance_status": self.provenance_status,
            "display_label": self.display_label,
            "legacy_alias": self.legacy_alias,
        }


@dataclass(frozen=True)
class CatalogSearchResult:
    catalog_dir: str
    total_definitions: int
    matched_count: int
    manufacturers_count: int
    entries: tuple[CatalogEntry, ...]

    def to_dict(self) -> dict[str, Any]:
        return {
            "catalog_dir": self.catalog_dir,
            "total_definitions": self.total_definitions,
            "matched_count": self.matched_count,
            "manufacturers_count": self.manufacturers_count,
            "entries": [entry.to_dict() for entry in self.entries],
        }


@dataclass(frozen=True)
class CatalogVerifyIssue:
    relative_path: str
    pillar_issues: tuple[str, ...]
    ini_issues: tuple[str, ...]

    def to_dict(self) -> dict[str, Any]:
        return {
            "relative_path": self.relative_path,
            "pillar_issues": list(self.pillar_issues),
            "ini_issues": list(self.ini_issues),
        }


@dataclass(frozen=True)
class CatalogVerifyResult:
    catalog_dir: str
    total_csvs: int
    valid_csvs: int
    invalid_csvs: int
    missing_inis: int
    stale_inis: int
    invalid_inis: int
    passed: bool
    issues: tuple[CatalogVerifyIssue, ...]

    def to_dict(self) -> dict[str, Any]:
        return {
            "catalog_dir": self.catalog_dir,
            "total_csvs": self.total_csvs,
            "valid_csvs": self.valid_csvs,
            "invalid_csvs": self.invalid_csvs,
            "missing_inis": self.missing_inis,
            "stale_inis": self.stale_inis,
            "invalid_inis": self.invalid_inis,
            "passed": self.passed,
            "issues": [issue.to_dict() for issue in self.issues],
        }


@dataclass(frozen=True)
class CatalogIniRegenResult:
    catalog_dir: str
    total_csvs: int
    up_to_date: int
    updated: int
    stale: int
    errors: int
    check_only: bool
    changed_files: tuple[str, ...]
    error_files: tuple[str, ...]

    def to_dict(self) -> dict[str, Any]:
        return {
            "catalog_dir": self.catalog_dir,
            "total_csvs": self.total_csvs,
            "up_to_date": self.up_to_date,
            "updated": self.updated,
            "stale": self.stale,
            "errors": self.errors,
            "check_only": self.check_only,
            "changed_files": list(self.changed_files),
            "error_files": list(self.error_files),
        }


@dataclass(frozen=True)
class SourcesVerifyResult:
    sources_dir: str
    manifest_documents: int
    verified_documents: int
    missing_files: tuple[str, ...]
    hash_mismatches: tuple[str, ...]
    unindexed_files: tuple[str, ...]
    missing_definitions: tuple[str, ...]
    passed: bool

    def to_dict(self) -> dict[str, Any]:
        return {
            "sources_dir": self.sources_dir,
            "manifest_documents": self.manifest_documents,
            "verified_documents": self.verified_documents,
            "missing_files": list(self.missing_files),
            "hash_mismatches": list(self.hash_mismatches),
            "unindexed_files": list(self.unindexed_files),
            "missing_definitions": list(self.missing_definitions),
            "passed": self.passed,
        }


def search_catalog(
    catalog_dir: Path,
    *,
    sources_dir: Path | None = None,
    query: str = "",
    manufacturer: str = "",
    prefix: str = "",
    min_registers: int = 0,
    limit: int | None = None,
) -> CatalogSearchResult:
    """Search and filter a definition catalog with optional official source provenance."""
    resolved_dir = catalog_dir.resolve()
    if prefix:
        normalized_prefix = prefix.strip().upper()
        if normalized_prefix not in VALID_PREFIXES:
            valid_list = ", ".join(sorted(VALID_PREFIXES))
            raise ValueError(f"Invalid prefix '{prefix}'. Expected one of: {valid_list}")
    else:
        normalized_prefix = ""

    if min_registers < 0:
        raise ValueError("min_registers must be >= 0")
    if limit is not None and limit <= 0:
        raise ValueError("limit must be > 0")

    csv_files = _fast_iter_definition_csvs(resolved_dir)
    total_definitions = len(csv_files)

    effective_sources = sources_dir
    if effective_sources is None:
        candidate_sources = resolved_dir.parent / "sources"
        if candidate_sources.is_dir():
            effective_sources = candidate_sources
    sources_by_def, sources_by_mfg, role_by_path = load_sources_index_with_roles(effective_sources)

    query_cf = query.strip().casefold()
    mfg_cf = manufacturer.strip().casefold()

    matched: list[CatalogEntry] = []
    manufacturers_seen: set[str] = set()

    for csv_path in csv_files:
        item_prefix, category, mfg, model, reg_count = _infer_entry_metadata(csv_path, resolved_dir)
        manufacturers_seen.add(mfg.casefold())

        if normalized_prefix and item_prefix != normalized_prefix:
            continue
        if mfg_cf and mfg_cf not in mfg.casefold():
            continue
        if reg_count < min_registers:
            continue

        try:
            rel_csv = csv_path.relative_to(resolved_dir).as_posix()
        except ValueError:
            continue
        rel_parts = rel_csv.split("/")
        range_name = rel_parts[1] if len(rel_parts) >= 3 else model
        folder_mfg = rel_parts[0] if len(rel_parts) >= 2 else mfg
        alias_info = resolve_legacy_range_alias(folder_mfg, range_name, category)
        display_label = str(alias_info["canonical_label"]) if alias_info else None
        legacy_alias = str(alias_info["key"]) if alias_info else None
        alias_terms = " ".join(alias_info.get("search_terms", ())) if alias_info else ""
        if query_cf:
            haystack = (
                f"{mfg} {model} {category} {csv_path.name} {rel_csv} "
                f"{display_label or ''} {legacy_alias or ''} {alias_terms}"
            ).casefold()
            if query_cf not in haystack:
                continue

        ini_path, indexed_source = _companion(csv_path)
        has_ini = ini_path.is_file()
        ini_rel: str | None = None
        if has_ini:
            try:
                ini_rel = ini_path.relative_to(resolved_dir).as_posix()
            except ValueError:
                ini_rel = ini_path.name

        try:
            size_kb = round(os.path.getsize(csv_path) / 1024, 1)
        except OSError:
            size_kb = 0.0

        # Resolve exact file provenance first, then manufacturer-level fallback
        src_docs = (
            sources_by_def.get(csv_path.name.casefold())
            or sources_by_mfg.get(_normalize_key(mfg))
            or sources_by_mfg.get(_normalize_key(folder_mfg), ())
        )
        effective_docs = (indexed_source,) if indexed_source else src_docs
        prov_status = classify_source_provenance(effective_docs, role_by_path)

        matched.append(
            CatalogEntry(
                manufacturer=mfg,
                model=model,
                prefix=item_prefix,
                category=category,
                filename=csv_path.name,
                relative_path=rel_csv,
                ini_relative_path=ini_rel,
                has_ini=has_ini,
                registers=reg_count,
                size_kb=size_kb,
                source_documents=effective_docs,
                provenance_status=prov_status,
                display_label=display_label,
                legacy_alias=legacy_alias,
            )
        )

    matched_count = len(matched)
    if limit is not None:
        matched = matched[:limit]

    return CatalogSearchResult(
        catalog_dir=str(resolved_dir),
        total_definitions=total_definitions,
        matched_count=matched_count,
        manufacturers_count=len(manufacturers_seen),
        entries=tuple(matched),
    )


_ORIG_RESOLVE_COMPANION_INI_PATH = resolve_companion_ini_path
_ORIG_EXPECTED_INI_BYTES = _expected_ini_bytes


def _verify_single_catalog_entry(
    csv_path: Path,
    resolved_dir: Path,
    *,
    strict_crlf: bool,
    check_ini_parity: bool,
    generator: Generator,
    use_fast_cache: bool,
) -> tuple[str, bool, int, int, int, tuple[str, ...], tuple[str, ...]] | None:
    """Verify one catalog CSV + optional companion INI; returns tuple for aggregation."""
    try:
        rel_csv = csv_path.relative_to(resolved_dir).as_posix()
    except ValueError:
        return None

    try:
        ini_path = resolve_companion_ini_path(csv_path)
    except (ValueError, OSError) as exc:
        _csv_ok, pillar_issues = verify_file_pillars(
            csv_path,
            strict_crlf=strict_crlf,
            generator=generator,
        )
        return (rel_csv, False, 0, 0, 0, tuple(pillar_issues) + (str(exc),), ())

    cache_key: tuple[Any, ...] | None = None
    if use_fast_cache:
        try:
            csv_st = csv_path.stat()
            csv_abs = os.path.normcase(os.path.abspath(os.fspath(csv_path)))
            if check_ini_parity:
                try:
                    ini_st = ini_path.stat()
                    ini_sig: tuple[Any, ...] = (
                        os.path.normcase(os.path.abspath(os.fspath(ini_path))),
                        ini_st.st_dev,
                        ini_st.st_ino,
                        ini_st.st_mtime_ns,
                        ini_st.st_size,
                    )
                except OSError:
                    ini_sig = (
                        os.path.normcase(os.path.abspath(os.fspath(ini_path))),
                        -1,
                        -1,
                        -1,
                        -1,
                    )
            else:
                ini_sig = ("", 0, 0, 0, 0)
            cache_key = (
                csv_abs,
                csv_st.st_dev,
                csv_st.st_ino,
                csv_st.st_mtime_ns,
                csv_st.st_size,
                *ini_sig,
                strict_crlf,
                check_ini_parity,
            )
            with _VERIFY_CACHE_LOCK:
                cached = _VERIFY_FILE_CACHE.get(cache_key)
                if cached is not None:
                    _VERIFY_FILE_CACHE.move_to_end(cache_key)
                    c_ok, c_miss, c_stale, c_inv, c_piss, c_iiss = cached
                    return (rel_csv, c_ok, c_miss, c_stale, c_inv, c_piss, c_iiss)
        except OSError:
            cache_key = None

    if use_fast_cache and check_ini_parity:
        csv_ok, pillar_issues_list, data_rows = _verify_file_pillars_core(
            csv_path,
            strict_crlf=strict_crlf,
            generator=generator,
            return_data_rows=True,
        )
    else:
        csv_ok, pillar_issues_list = verify_file_pillars(
            csv_path,
            strict_crlf=strict_crlf,
            generator=generator,
        )
        data_rows = None

    miss = 0
    stale = 0
    inv = 0
    ini_issues: list[str] = []
    if check_ini_parity:
        if not ini_path.is_file():
            miss = 1
            ini_issues.append(f"Missing companion INI: {ini_path.name}")
        else:
            if use_fast_cache:
                try:
                    actual_bytes = ini_path.read_bytes()
                except OSError as exc:
                    inv = 1
                    ini_issues.append(f"Cannot read INI {ini_path.name}: {exc}")
                    actual_bytes = None
                if actual_bytes is not None:
                    ini_ok, ini_err = _verify_ini_content(ini_path, actual_bytes)
                    if not ini_ok:
                        inv = 1
                        ini_issues.extend(ini_err)
                    else:
                        expected_bytes: bytes | None = None
                        render_errs: list[str] = []
                        if data_rows and csv_ok:
                            try:
                                content, _skipped = render_webdynsun_ini_from_rows(
                                    data_rows, split_64bit=False
                                )
                                expected_bytes = content.encode("utf-8")
                            except Exception as exc:
                                render_errs = [f"INI render failed for {csv_path.name}: {exc}"]
                        else:
                            expected_bytes, render_errs = _expected_ini_bytes(csv_path)
                        if render_errs:
                            inv = 1
                            ini_issues.extend(render_errs)
                        elif expected_bytes is not None and actual_bytes != expected_bytes:
                            stale = 1
                            ini_issues.append(
                                f"Companion INI {ini_path.name} is stale relative to {csv_path.name}"
                            )
            else:
                ini_ok, ini_err = verify_webdynsun_ini(ini_path)
                if not ini_ok:
                    inv = 1
                    ini_issues.extend(ini_err)
                else:
                    expected_bytes, render_errs = _expected_ini_bytes(csv_path)
                    if render_errs:
                        inv = 1
                        ini_issues.extend(render_errs)
                    elif expected_bytes is not None:
                        try:
                            actual_bytes = ini_path.read_bytes()
                        except OSError as exc:
                            inv = 1
                            ini_issues.append(f"Cannot read INI {ini_path.name}: {exc}")
                        else:
                            if actual_bytes != expected_bytes:
                                stale = 1
                                ini_issues.append(
                                    f"Companion INI {ini_path.name} is stale relative to {csv_path.name}"
                                )

    p_tup = tuple(pillar_issues_list)
    i_tup = tuple(ini_issues)
    if cache_key is not None:
        with _VERIFY_CACHE_LOCK:
            _VERIFY_FILE_CACHE[cache_key] = (csv_ok, miss, stale, inv, p_tup, i_tup)
            _VERIFY_FILE_CACHE.move_to_end(cache_key)
            if len(_VERIFY_FILE_CACHE) > _VERIFY_CACHE_MAX:
                _VERIFY_FILE_CACHE.popitem(last=False)

    return (rel_csv, csv_ok, miss, stale, inv, p_tup, i_tup)


def _verify_catalog_worker_chunk(
    args: tuple[list[tuple[Path, str]], bool, bool],
) -> list[tuple[str, bool, int, int, int, tuple[str, ...], tuple[str, ...], tuple[Any, ...] | None]]:
    """ProcessPool worker verifying a chunk of catalog CSV/INI pairs."""
    items, strict_crlf, check_ini_parity = args
    gen = Generator()
    out: list[
        tuple[str, bool, int, int, int, tuple[str, ...], tuple[str, ...], tuple[Any, ...] | None]
    ] = []
    for csv_path, rel_csv in items:
        try:
            ini_path = resolve_companion_ini_path(csv_path)
        except (ValueError, OSError) as exc:
            _ok, p_iss = verify_file_pillars(csv_path, strict_crlf=strict_crlf, generator=gen)
            out.append((rel_csv, False, 0, 0, 0, tuple(p_iss) + (str(exc),), (), None))
            continue

        cache_key: tuple[Any, ...] | None = None
        try:
            csv_st = csv_path.stat()
            csv_abs = os.path.normcase(os.path.abspath(os.fspath(csv_path)))
            if check_ini_parity:
                try:
                    ini_st = ini_path.stat()
                    ini_sig: tuple[Any, ...] = (
                        os.path.normcase(os.path.abspath(os.fspath(ini_path))),
                        ini_st.st_dev,
                        ini_st.st_ino,
                        ini_st.st_mtime_ns,
                        ini_st.st_size,
                    )
                except OSError:
                    ini_sig = (
                        os.path.normcase(os.path.abspath(os.fspath(ini_path))),
                        -1,
                        -1,
                        -1,
                        -1,
                    )
            else:
                ini_sig = ("", 0, 0, 0, 0)
            cache_key = (
                csv_abs,
                csv_st.st_dev,
                csv_st.st_ino,
                csv_st.st_mtime_ns,
                csv_st.st_size,
                *ini_sig,
                strict_crlf,
                check_ini_parity,
            )
        except OSError:
            cache_key = None

        if check_ini_parity:
            csv_ok, p_list, data_rows = _verify_file_pillars_core(
                csv_path, strict_crlf=strict_crlf, generator=gen, return_data_rows=True
            )
        else:
            csv_ok, p_list = verify_file_pillars(csv_path, strict_crlf=strict_crlf, generator=gen)
            data_rows = None

        miss = 0
        stale = 0
        inv = 0
        ini_issues: list[str] = []
        if check_ini_parity:
            if not ini_path.is_file():
                miss = 1
                ini_issues.append(f"Missing companion INI: {ini_path.name}")
            else:
                try:
                    actual_bytes = ini_path.read_bytes()
                except OSError as exc:
                    inv = 1
                    ini_issues.append(f"Cannot read INI {ini_path.name}: {exc}")
                    actual_bytes = None
                if actual_bytes is not None:
                    ini_ok, ini_err = _verify_ini_content(ini_path, actual_bytes)
                    if not ini_ok:
                        inv = 1
                        ini_issues.extend(ini_err)
                    else:
                        expected_bytes: bytes | None = None
                        render_errs: list[str] = []
                        if data_rows and csv_ok:
                            try:
                                content, _skipped = render_webdynsun_ini_from_rows(
                                    data_rows, split_64bit=False
                                )
                                expected_bytes = content.encode("utf-8")
                            except Exception as exc:
                                render_errs = [f"INI render failed for {csv_path.name}: {exc}"]
                        else:
                            expected_bytes, render_errs = _expected_ini_bytes(csv_path)
                        if render_errs:
                            inv = 1
                            ini_issues.extend(render_errs)
                        elif expected_bytes is not None and actual_bytes != expected_bytes:
                            stale = 1
                            ini_issues.append(
                                f"Companion INI {ini_path.name} is stale relative to {csv_path.name}"
                            )
        out.append((rel_csv, csv_ok, miss, stale, inv, tuple(p_list), tuple(ini_issues), cache_key))
    return out


def verify_catalog(
    catalog_dir: Path,
    *,
    strict_crlf: bool = True,
    check_ini_parity: bool = True,
) -> CatalogVerifyResult:
    """Verify every CSV definition against the 5 Pillars and optional Classic INI parity."""
    resolved_dir = catalog_dir.resolve()
    csv_files = _fast_iter_definition_csvs(resolved_dir)
    generator = Generator()

    use_fast_cache = (
        verify_file_pillars is _ORIG_VERIFY_FILE_PILLARS
        and resolve_companion_ini_path is _ORIG_RESOLVE_COMPANION_INI_PATH
        and verify_webdynsun_ini is _ORIG_VERIFY_WEBDYNSUN_INI
        and render_webdynsun_ini_from_rows is _ORIG_RENDER_INI_FROM_ROWS
        and _expected_ini_bytes is _ORIG_EXPECTED_INI_BYTES
    )

    valid_csvs = 0
    invalid_csvs = 0
    missing_inis = 0
    stale_inis = 0
    invalid_inis = 0
    issues: list[CatalogVerifyIssue] = []

    if len(csv_files) >= 32 and use_fast_cache:
        # Fast cache lookup first; dispatch only cold misses to ProcessPoolExecutor
        resolved_prefix = os.fspath(resolved_dir)
        if not resolved_prefix.endswith(os.sep):
            resolved_prefix += os.sep
        prefix_len = len(resolved_prefix)

        results: list[tuple[str, bool, int, int, int, tuple[str, ...], tuple[str, ...]]] = []
        misses: list[tuple[Path, str]] = []

        def _probe_cache(
            csv_path: Path,
        ) -> tuple[
            tuple[str, bool, int, int, int, tuple[str, ...], tuple[str, ...]] | None,
            tuple[Path, str] | None,
        ]:
            raw_p = os.fspath(csv_path)
            if raw_p.startswith(resolved_prefix):
                rel_csv = raw_p[prefix_len:].replace("\\", "/")
            else:
                try:
                    rel_csv = csv_path.relative_to(resolved_dir).as_posix()
                except ValueError:
                    return None, None
            try:
                ini_path = resolve_companion_ini_path(csv_path)
            except (ValueError, OSError):
                return None, (csv_path, rel_csv)
            try:
                csv_st = csv_path.stat()
                csv_abs = os.path.normcase(os.path.abspath(raw_p))
                if check_ini_parity:
                    try:
                        ini_st = ini_path.stat()
                        ini_sig: tuple[Any, ...] = (
                            os.path.normcase(os.path.abspath(os.fspath(ini_path))),
                            ini_st.st_dev,
                            ini_st.st_ino,
                            ini_st.st_mtime_ns,
                            ini_st.st_size,
                        )
                    except OSError:
                        ini_sig = (
                            os.path.normcase(os.path.abspath(os.fspath(ini_path))),
                            -1,
                            -1,
                            -1,
                            -1,
                        )
                else:
                    ini_sig = ("", 0, 0, 0, 0)
                ck = (
                    csv_abs,
                    csv_st.st_dev,
                    csv_st.st_ino,
                    csv_st.st_mtime_ns,
                    csv_st.st_size,
                    *ini_sig,
                    strict_crlf,
                    check_ini_parity,
                )
            except OSError:
                return None, (csv_path, rel_csv)
            with _VERIFY_CACHE_LOCK:
                cached = _VERIFY_FILE_CACHE.get(ck)
                if cached is not None:
                    _VERIFY_FILE_CACHE.move_to_end(ck)
                    c_ok, c_miss, c_stale, c_inv, c_piss, c_iiss = cached
                    return (rel_csv, c_ok, c_miss, c_stale, c_inv, c_piss, c_iiss), None
            return None, (csv_path, rel_csv)

        with ThreadPoolExecutor(max_workers=min(os.cpu_count() or 4, 8)) as tex:
            for hit, miss_item in tex.map(_probe_cache, csv_files):
                if hit is not None:
                    results.append(hit)
                elif miss_item is not None:
                    misses.append(miss_item)

        if len(misses) >= 32:
            n_workers = min(os.cpu_count() or 4, 12)
            chunk_size = (len(misses) + n_workers - 1) // n_workers
            chunks = [
                (misses[i : i + chunk_size], strict_crlf, check_ini_parity)
                for i in range(0, len(misses), chunk_size)
            ]
            try:
                with ProcessPoolExecutor(max_workers=n_workers) as pex:
                    for sub in pex.map(_verify_catalog_worker_chunk, chunks):
                        for rel_csv, csv_ok, m, s, iv, p_tup, i_tup, ck in sub:
                            results.append((rel_csv, csv_ok, m, s, iv, p_tup, i_tup))
                            if ck is not None:
                                with _VERIFY_CACHE_LOCK:
                                    _VERIFY_FILE_CACHE[ck] = (csv_ok, m, s, iv, p_tup, i_tup)
                                    _VERIFY_FILE_CACHE.move_to_end(ck)
                                    if len(_VERIFY_FILE_CACHE) > _VERIFY_CACHE_MAX:
                                        _VERIFY_FILE_CACHE.popitem(last=False)
                misses = []
            except Exception:
                pass

        for csv_path, _rel in misses:
            res = _verify_single_catalog_entry(
                csv_path,
                resolved_dir,
                strict_crlf=strict_crlf,
                check_ini_parity=check_ini_parity,
                generator=generator,
                use_fast_cache=True,
            )
            if res is not None:
                results.append(res)
    else:
        results = [
            item
            for csv_path in csv_files
            if (
                item := _verify_single_catalog_entry(
                    csv_path,
                    resolved_dir,
                    strict_crlf=strict_crlf,
                    check_ini_parity=check_ini_parity,
                    generator=generator,
                    use_fast_cache=use_fast_cache,
                )
            )
            is not None
        ]

    for item in results:
        if item is None:
            continue
        rel_csv, csv_ok, miss, stale, inv, p_tup, i_tup = item
        if csv_ok:
            valid_csvs += 1
        else:
            invalid_csvs += 1
        missing_inis += miss
        stale_inis += stale
        invalid_inis += inv
        if p_tup or i_tup:
            issues.append(
                CatalogVerifyIssue(
                    relative_path=rel_csv,
                    pillar_issues=p_tup,
                    ini_issues=i_tup,
                )
            )

    passed = (
        len(csv_files) > 0
        and invalid_csvs == 0
        and missing_inis == 0
        and stale_inis == 0
        and invalid_inis == 0
    )

    return CatalogVerifyResult(
        catalog_dir=str(resolved_dir),
        total_csvs=len(csv_files),
        valid_csvs=valid_csvs,
        invalid_csvs=invalid_csvs,
        missing_inis=missing_inis,
        stale_inis=stale_inis,
        invalid_inis=invalid_inis,
        passed=passed,
        issues=tuple(issues),
    )


def regenerate_catalog_inis(
    catalog_dir: Path,
    *,
    check_only: bool = False,
) -> CatalogIniRegenResult:
    """Deterministically regenerate (or dry-run audit) all companion WebdynSun Classic INIs."""
    resolved_dir = catalog_dir.resolve()
    csv_files = _fast_iter_definition_csvs(resolved_dir)

    up_to_date = 0
    updated = 0
    stale = 0
    errors = 0
    changed_files: list[str] = []
    error_files: list[str] = []

    for csv_path in csv_files:
        try:
            rel_csv = csv_path.relative_to(resolved_dir).as_posix()
        except ValueError:
            continue
        try:
            ini_path, indexed_source = _companion(csv_path)
        except (ValueError, OSError) as exc:
            errors += 1
            error_files.append(f"{rel_csv}: {exc}")
            continue
        expected_bytes, render_errs = _expected_ini_bytes(csv_path)
        if render_errs or expected_bytes is None:
            errors += 1
            error_files.append(f"{rel_csv}: {'; '.join(render_errs)}")
            continue

        actual_bytes: bytes | None = None
        if ini_path.is_file():
            try:
                actual_bytes = ini_path.read_bytes()
            except OSError as exc:
                errors += 1
                error_files.append(f"{rel_csv}: {exc}")
                continue

        if actual_bytes == expected_bytes:
            up_to_date += 1
            continue

        try:
            ini_rel = ini_path.relative_to(resolved_dir).as_posix()
        except ValueError:
            ini_rel = str(ini_path)

        if check_only:
            stale += 1
            changed_files.append(ini_rel)
            continue

        if indexed_source:
            errors += 1
            error_files.append(f"{rel_csv}: regenerate the indexed set from its source")
            continue
        try:
            ini_path.parent.mkdir(parents=True, exist_ok=True)
            ok, conversion_errors = convert_sunpm_csv_to_webdynsun_ini(
                csv_path, ini_path, split_64bit=False
            )
            if not ok:
                errors += 1
                error_files.append(f"{rel_csv}: {conversion_errors}")
                continue
        except Exception as exc:
            errors += 1
            error_files.append(f"{rel_csv}: {exc}")
            continue

        updated += 1
        changed_files.append(ini_rel)

    return CatalogIniRegenResult(
        catalog_dir=str(resolved_dir),
        total_csvs=len(csv_files),
        up_to_date=up_to_date,
        updated=updated,
        stale=stale,
        errors=errors,
        check_only=check_only,
        changed_files=tuple(changed_files),
        error_files=tuple(error_files),
    )


def verify_sources_manifest(
    sources_dir: Path,
    catalog_dir: Path | None = None,
) -> SourcesVerifyResult:
    """Verify ``sources/MANIFEST.json`` SHA-256 fixity, unindexed orphans, and catalog links."""
    resolved_sources = sources_dir.resolve()
    manifest_path = resolved_sources / "MANIFEST.json"
    if not manifest_path.is_file():
        return SourcesVerifyResult(
            sources_dir=str(resolved_sources),
            manifest_documents=0,
            verified_documents=0,
            missing_files=("MANIFEST.json",),
            hash_mismatches=(),
            unindexed_files=(),
            missing_definitions=(),
            passed=False,
        )

    payload = json.loads(manifest_path.read_text(encoding="utf-8"))
    docs = payload.get("documents", []) if isinstance(payload, dict) else []

    known_defs: set[str] | None = None
    if catalog_dir is not None and catalog_dir.is_dir():
        known_defs = {p.name for p in iter_definition_csvs(catalog_dir)}

    indexed_rel_paths: set[str] = set()
    missing_files: list[str] = []
    hash_mismatches: list[str] = []
    missing_definitions: list[str] = []
    verified = 0

    for entry in docs:
        if not isinstance(entry, dict):
            continue
        raw_rel = str(entry.get("relative_path", "")).strip()
        if not raw_rel:
            continue
        rel_under_sources = raw_rel[8:] if raw_rel.startswith("sources/") else raw_rel
        indexed_rel_paths.add(rel_under_sources)

        target = (resolved_sources / rel_under_sources).resolve()
        if not target.is_relative_to(resolved_sources) or not target.is_file():
            missing_files.append(raw_rel)
            continue

        expected_sha = str(entry.get("sha256", "")).strip().lower()
        expected_size = entry.get("size_bytes")
        with target.open("rb") as fp:
            actual_sha = hashlib.file_digest(fp, "sha256").hexdigest().lower()
        actual_size = target.stat().st_size
        if expected_sha and actual_sha != expected_sha:
            hash_mismatches.append(f"{raw_rel}: sha256 {actual_sha[:12]} != {expected_sha[:12]}")
            continue
        if isinstance(expected_size, int) and actual_size != expected_size:
            hash_mismatches.append(f"{raw_rel}: size {actual_size} != {expected_size}")
            continue

        if known_defs is not None:
            for def_name in entry.get("definitions_generated") or []:
                if isinstance(def_name, str) and def_name and def_name not in known_defs:
                    missing_definitions.append(f"{raw_rel} -> {def_name}")

        verified += 1

    supported_exts = {
        ".pdf",
        ".xlsx",
        ".xls",
        ".xlsm",
        ".csv",
        ".html",
        ".htm",
        ".xml",
        ".json",
        ".md",
        ".png",
    }
    generated_source_docs = {"README.md", "README_DOC.md", "SOURCES.md"}
    viewer_asset_dirs = {"images", "scripts", "licence"}
    unindexed_files: list[str] = []
    for disk_file in sorted(resolved_sources.rglob("*")):
        if not disk_file.is_file() or not disk_file.resolve().is_relative_to(resolved_sources):
            continue
        rel_parts = disk_file.relative_to(resolved_sources).parts
        if len(rel_parts) <= 1:
            continue
        if any(part in viewer_asset_dirs for part in rel_parts[:-1]):
            continue
        if (
            disk_file.name in generated_source_docs
            or disk_file.name.startswith(("~$", ".~lock.", "."))
            or disk_file.suffix.lower() not in supported_exts
        ):
            continue
        rel = disk_file.relative_to(resolved_sources).as_posix()
        if rel not in indexed_rel_paths:
            unindexed_files.append(f"sources/{rel}")

    passed = (
        len(docs) > 0
        and not missing_files
        and not hash_mismatches
        and not unindexed_files
        and not missing_definitions
    )
    return SourcesVerifyResult(
        sources_dir=str(resolved_sources),
        manifest_documents=len(docs),
        verified_documents=verified,
        missing_files=tuple(missing_files),
        hash_mismatches=tuple(hash_mismatches),
        unindexed_files=tuple(unindexed_files),
        missing_definitions=tuple(missing_definitions),
        passed=passed,
    )
