#!/usr/bin/env python3
"""Build and validate a categorized production catalog in a new local directory."""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import re
import shutil
import sys
import tempfile
from collections import defaultdict
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path, PurePosixPath, PureWindowsPath
from typing import Any
from urllib.parse import quote

REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from DefFileGenerator.io_utils import iter_definition_csvs, staged_text_output  # noqa: E402
from DefFileGenerator.production_governor import verify_file_pillars  # noqa: E402
from DefFileGenerator.versioning import generate_catalog_readme, update_range_versions  # noqa: E402
from DefFileGenerator.webdynsun_ini import (  # noqa: E402
    render_webdynsun_ini_from_rows,
    verify_webdynsun_ini,
)
from scripts.generate_definitions_catalog import write_production_machine_catalog  # noqa: E402
from scripts.generate_from_wdn_share import ensure_local_output_path  # noqa: E402

MAX_FILE_BYTES = 25 * 1024 * 1024
SAFE_SEGMENT = re.compile(r"[A-Za-z0-9][A-Za-z0-9_.-]{0,117}")
SHA256 = re.compile(r"[0-9a-f]{64}")
WINDOWS_RESERVED = re.compile(r"(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?", re.IGNORECASE)
LEGACY_RANGE_CATEGORIES = {
    ("abb", "terra_ac_charger"): "Charger",
    ("sma", "clustercontroller"): "Logger",
    ("sma", "comgateway"): "Logger",
    ("sma", "datamanager_m"): "Logger",
    ("sma", "energy"): "Meter",
    ("sma", "webbox"): "Logger",
}


@dataclass(frozen=True)
class Definition:
    csv_path: Path
    manufacturer: str
    range_name: str
    category: str

    @property
    def key(self) -> tuple[str, str, str]:
        return (
            self.manufacturer.casefold(),
            self.range_name.casefold(),
            self.csv_path.name.casefold(),
        )

    @property
    def range_dir(self) -> Path:
        return self.csv_path.parent.parent

    @property
    def ini_path(self) -> Path:
        return self.range_dir / "WebdynSun" / self.csv_path.with_suffix(".ini").name


@dataclass
class BuildCounts:
    pairs: int = 0
    overrides: int = 0
    archived_source_ranges: int = 0
    legacy_inis_preserved: int = 0
    sunpm_only_registers: int = 0


class SourceArchive:
    def __init__(self, root: Path) -> None:
        self.root = root
        self.candidates = _archive_index(root)
        self.aliases = _archive_aliases(root)
        self.digest = lru_cache(maxsize=256)(_file_sha256)

    def find(self, filename: str, digest: str) -> Path | None:
        for path in self.candidates.get(filename.casefold(), []):
            if self.digest(path) == digest:
                return path.relative_to(self.root)
        for path in self.aliases.get(digest, []):
            if self.digest(path) == digest:
                return path.relative_to(self.root)
        return None


def _validate_segment(name: str) -> str:
    if not SAFE_SEGMENT.fullmatch(name) or name.endswith(".") or WINDOWS_RESERVED.fullmatch(name):
        raise ValueError(f"Invalid catalog folder name: {name!r}")
    return name


def _local_file(path: Path, root: Path) -> Path:
    if not path.resolve(strict=True).is_relative_to(root) or not path.is_file():
        raise ValueError(f"Expected a regular file inside {root}: {path}")
    if path.stat().st_size > MAX_FILE_BYTES:
        raise ValueError(f"File exceeds the {MAX_FILE_BYTES}-byte catalog limit: {path}")
    return path


def _read_object(path: Path, *, optional: bool = False) -> dict[str, Any]:
    if optional and not path.exists():
        return {}
    _local_file(path, path.parent.resolve())
    payload = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(payload, dict):
        raise ValueError(f"Expected a JSON object in {path}")
    return payload


def _load_categories(path: Path | None) -> dict[tuple[str, str], str]:
    categories = {}
    if path is not None:
        for key, category in _read_object(ensure_local_output_path(path)).items():
            parts = key.split("/")
            if len(parts) != 2 or not isinstance(category, str):
                raise ValueError(f"Expected a Manufacturer/Range entry with a category: {key!r}")
            manufacturer, range_name = (_validate_segment(part).casefold() for part in parts)
            categories[manufacturer, range_name] = _validate_segment(category)
    return categories


def _csv_category(path: Path) -> str:
    with path.open(encoding="utf-8", newline="") as handle:
        header = next(csv.reader(handle, delimiter=";", strict=True), [])
    if len(header) != 11:
        raise ValueError(f"Expected an 11-column WebdynSunPM header: {path}")
    return header[1]


def _inventory(
    root: Path, categories: dict[tuple[str, str], str], *, overrides: bool = False
) -> dict[tuple[str, str, str], Definition]:
    inventory: dict[tuple[str, str, str], Definition] = {}
    for path in iter_definition_csvs(root):
        parts = path.relative_to(root).parts
        if parts[-2:-1] != ("WebdynSunPM",) or len(parts) not in (4, 5):
            raise ValueError(f"Unexpected WebdynSunPM definition path: {path}")
        _local_file(path, root)
        manufacturer, range_name = _validate_segment(parts[0]), _validate_segment(parts[-3])
        if overrides and len(parts) != 5:
            raise ValueError(f"Override paths must include a category directory: {path}")
        range_key = (manufacturer.casefold(), range_name.casefold())
        category = None if overrides else categories.get(range_key)
        if category is None:
            category = parts[1] if len(parts) == 5 else LEGACY_RANGE_CATEGORIES.get(range_key)
        if category is None:
            category = _csv_category(path)
        definition = Definition(path, manufacturer, range_name, _validate_segment(category))
        if definition.key in inventory:
            raise ValueError(f"Ambiguous equipment definition: {path}")
        inventory[definition.key] = definition
    if not inventory:
        raise ValueError(f"No equipment definitions found in {root}")
    return inventory


def _file_sha256(path: Path) -> str:
    with path.open("rb") as handle:
        return hashlib.file_digest(handle, "sha256").hexdigest()


def _archive_index(root: Path) -> dict[str, list[Path]]:
    candidates: dict[str, list[Path]] = defaultdict(list)
    for path in sorted(root.glob("*")):
        if path.is_dir() and not path.is_symlink() and path.resolve() == path:
            for source in sorted(path.rglob("*")):
                if (
                    source.is_file()
                    and source.resolve().is_relative_to(root)
                    and source.stat().st_size <= MAX_FILE_BYTES
                ):
                    candidates[source.name.casefold()].append(source)
    return candidates


def _archive_aliases(root: Path) -> dict[str, list[Path]]:
    aliases: dict[str, list[Path]] = defaultdict(list)
    manifest = _read_object(root / "MANIFEST.json", optional=True)
    documents = manifest.get("documents", [])
    if not isinstance(documents, list):
        raise ValueError(f"Expected a documents array in {root / 'MANIFEST.json'}")
    for record in documents:
        if not isinstance(record, dict):
            raise ValueError(f"Invalid source record in {root / 'MANIFEST.json'}")
        digest, raw_path = record.get("sha256"), record.get("relative_path")
        if (
            not isinstance(digest, str)
            or not SHA256.fullmatch(digest)
            or not isinstance(raw_path, str)
            or "\\" in raw_path
        ):
            raise ValueError(f"Invalid source digest or path in {root / 'MANIFEST.json'}")
        relative = PurePosixPath(raw_path)
        if relative.parts[:1] != ("sources",) or ".." in relative.parts:
            raise ValueError(f"Source manifest path escapes the archive: {raw_path}")
        file = root.joinpath(*relative.parts[1:])
        if file.is_file() and file.resolve().is_relative_to(root):
            aliases[digest].append(_local_file(file, root))
    return aliases


def _provenance(
    baseline: dict[str, Any], override: dict[str, Any]
) -> tuple[list[dict[str, Any]], dict[str, list[str]]]:
    sources: dict[str, dict[str, Any]] = {}
    for manifest in (baseline, override):
        entries = manifest.get("sources", [])
        if not isinstance(entries, list):
            raise ValueError("VERSIONS.json sources must be an array")
        for entry in entries:
            if not isinstance(entry, dict):
                raise ValueError("VERSIONS.json source entries must be objects")
            name, digest, size = entry.get("filename"), entry.get("sha256"), entry.get("size_bytes")
            if (
                not isinstance(name, str)
                or not name.strip()
                or any(char in name for char in "\r\n\x00")
                or PureWindowsPath(name).name != name
                or not isinstance(digest, str)
                or not SHA256.fullmatch(digest)
                or type(size) is not int
                or size < 0
            ):
                raise ValueError(f"Invalid source provenance in VERSIONS.json: {entry!r}")
            sources[name] = entry

    file_sources: dict[str, list[str]] = {}
    files = override.get("files", {})
    if not isinstance(files, dict):
        raise ValueError("Override VERSIONS.json files must be an object")
    for file, record in files.items():
        if not isinstance(record, dict):
            raise ValueError(f"Invalid file provenance for {file!r}")
        if "sources" not in record:
            continue
        declared = record["sources"]
        if not isinstance(declared, list) or any(
            not isinstance(source, str) or source not in sources for source in declared
        ):
            raise ValueError(f"Undeclared source for {file!r}")
        file_sources[file] = declared
        if file.startswith("WebdynSunPM/"):
            file_sources[f"WebdynSun/{Path(file).with_suffix('.ini').name}"] = declared
    return list(sources.values()), file_sources


def _write_text(path: Path, content: str) -> None:
    with staged_text_output(str(path), encoding="utf-8") as handle:
        handle.write(content)


def _readme_source(source: dict[str, Any], archive: SourceArchive) -> tuple[str, bool]:
    filename = str(source["filename"])
    label = filename.replace("`", "&#96;").replace("[", "&#91;").replace("]", "&#93;")
    sha = source["sha256"]
    path = archive.find(filename, sha)
    if path is not None:
        relative = quote(path.as_posix())
        return f"- [`{label}`](../../../../sources/{relative})", True
    return f"- `{label}` (`{sha}`)", False


def _write_range_readme(
    destination: Path,
    manifest: dict[str, Any],
    archive: SourceArchive,
    skipped: int,
) -> bool:
    lines = [
        f"# {manifest['manufacturer']} {manifest['range']}",
        "",
        f"[{manifest['category']} catalog](../README.md) · [File versions](./VERSIONS.json)",
        "",
        "## Definition files",
        "",
        "| File | Version | Registers / variables |",
        "|---|---:|---:|",
    ]
    for file, record in sorted(manifest["files"].items(), reverse=True):
        lines.append(
            f"| [`{file}`](./{quote(file)}) | {record['version']} | {record['register_count']:,} |"
        )
    if skipped:
        lines.extend(["", f"WebdynSun conversion omitted {skipped:,} WebdynSunPM registers."])
    lines.extend(["", "## Source documents", ""])
    has_archive_link = False
    for source in manifest["sources"]:
        row, linked = _readme_source(source, archive)
        lines.append(row)
        has_archive_link |= linked
    if not manifest["sources"]:
        lines.append("Source documents have yet to be verified for this definition.")
    _write_text(destination / "README.md", "\n".join(lines) + "\n")
    return has_archive_link


def _write_pair(
    definition: Definition,
    prior: Definition | None,
    prior_manifest: dict[str, Any],
    destination: Path,
    counts: BuildCounts,
) -> int:
    csv_path = destination / "WebdynSunPM" / definition.csv_path.name
    ini_path = destination / "WebdynSun" / definition.ini_path.name
    shutil.copyfile(definition.csv_path, csv_path)
    ok, issues = verify_file_pillars(csv_path, strict_crlf=True)
    if not ok:
        raise ValueError(f"{definition.csv_path}: {issues}")
    with csv_path.open(encoding="utf-8", newline="") as handle:
        reader = csv.reader(handle, delimiter=";", strict=True)
        next(reader)
        rows = [row for row in reader if any(field.strip() for field in row)]
    for row in rows:
        if row[6].strip().upper().startswith("CMD_") and row[10].strip() not in {"0", "1"}:
            raise ValueError(
                f"Command register requires Action 0 or 1: {definition.csv_path}:{row[0]}"
            )

    rendered, skipped = render_webdynsun_ini_from_rows(rows)
    ini_bytes = rendered.encode("utf-8")
    if prior is not None and prior.ini_path.is_file():
        previous_csv = prior_manifest["files"].get(f"WebdynSunPM/{prior.csv_path.name}", {})
        previous_ini = _local_file(prior.ini_path, prior.range_dir).read_bytes()
        if previous_csv.get("sha256") == _file_sha256(csv_path) and previous_ini != ini_bytes:
            ini_bytes = previous_ini
            counts.legacy_inis_preserved += 1
    ini_path.write_bytes(ini_bytes)
    ok, issues = verify_webdynsun_ini(ini_path)
    if not ok:
        raise ValueError(f"{definition.csv_path}: {issues}")
    return len(skipped)


def _write_catalog_readmes(catalog: Path) -> None:
    for manufacturer in sorted(path for path in catalog.iterdir() if path.is_dir()):
        category_links = []
        for category in sorted(path for path in manufacturer.iterdir() if path.is_dir()):
            range_links = [
                f"- [{path.name}](./{quote(path.name)}/README.md)"
                for path in sorted(category.iterdir())
                if path.is_dir()
            ]
            _write_text(
                category / "README.md",
                "\n".join([f"# {manufacturer.name} {category.name}", "", *range_links]) + "\n",
            )
            category_links.append(
                f"- [{category.name}](./{quote(category.name)}/README.md) ({len(range_links)} ranges)"
            )
        _write_text(
            manufacturer / "README.md",
            "\n".join([f"# {manufacturer.name}", "", *category_links]) + "\n",
        )


def _write_range(
    groups: list[Definition],
    staging: Path,
    baseline: dict[tuple[str, str, str], Definition],
    overrides: dict[tuple[str, str, str], Definition],
    archive: SourceArchive,
    counts: BuildCounts,
) -> None:
    first = groups[0]
    destination = staging / first.manufacturer / first.category / first.range_name
    (destination / "WebdynSunPM").mkdir(parents=True)
    (destination / "WebdynSun").mkdir()
    prior_dir = next(
        (baseline[item.key].range_dir for item in groups if item.key in baseline), None
    )
    override_dir = next(
        (overrides[item.key].range_dir for item in groups if item.key in overrides), None
    )
    prior = _read_object(prior_dir / "VERSIONS.json") if prior_dir is not None else {"files": {}}
    prior_files = prior.get("files")
    if not isinstance(prior_files, dict) or any(
        not isinstance(item, dict) for item in prior_files.values()
    ):
        raise ValueError(f"Invalid files inventory in {prior_dir}/VERSIONS.json")
    if prior_dir is not None:
        _write_text(
            destination / "VERSIONS.json", json.dumps(prior, indent=2, ensure_ascii=False) + "\n"
        )
    extra = (
        _read_object(override_dir / "VERSIONS.json", optional=True)
        if override_dir is not None
        else {}
    )
    sources, file_sources = _provenance(prior, extra)
    skipped = sum(
        _write_pair(item, baseline.get(item.key), prior, destination, counts) for item in groups
    )
    manifest = update_range_versions(
        destination,
        category=first.category,
        archived_sources=sources,
        file_sources=file_sources,
    )
    counts.archived_source_ranges += _write_range_readme(destination, manifest, archive, skipped)
    counts.sunpm_only_registers += skipped


def rebuild_production(
    baseline: Path,
    output: Path,
    *,
    overrides: Path | None = None,
    range_categories: Path | None = None,
    sources: Path | None = None,
) -> BuildCounts:
    """Rebuild into a sibling staging directory and publish a complete new local tree."""
    baseline = ensure_local_output_path(baseline)
    output = ensure_local_output_path(output)
    overrides = ensure_local_output_path(overrides) if overrides is not None else None
    if not output.parent.is_dir() or output.exists():
        raise ValueError(
            f"Output must be a new directory under an existing local directory: {output}"
        )
    for input_root in (baseline, overrides):
        if input_root is not None and (
            output.is_relative_to(input_root) or input_root.is_relative_to(output)
        ):
            raise ValueError(f"Output overlaps the input catalog: {input_root}")

    source_root = ensure_local_output_path(
        sources if sources is not None else baseline.parent / "sources"
    )
    if sources is not None and not source_root.is_dir():
        raise ValueError(f"Source archive directory does not exist: {source_root}")
    if output.is_relative_to(source_root) or source_root.is_relative_to(output):
        raise ValueError(f"Output overlaps the source archive: {source_root}")
    categories = _load_categories(range_categories)
    previous = _inventory(baseline, categories)
    changes = _inventory(overrides, categories, overrides=True) if overrides is not None else {}
    groups: dict[tuple[str, str, str], list[Definition]] = defaultdict(list)
    locations: dict[tuple[str, str], tuple[str, str, str]] = {}
    for item in sorted((previous | changes).values(), key=lambda item: item.key):
        location = (item.manufacturer, item.category, item.range_name)
        if locations.setdefault(item.key[:2], location) != location:
            raise ValueError(f"Conflicting category or capitalization for range {item.key[:2]}")
        groups[location].append(item)

    archive = SourceArchive(source_root)
    counts = BuildCounts(pairs=len(previous | changes), overrides=len(changes))
    with tempfile.TemporaryDirectory(prefix=".production-rebuild-", dir=output.parent) as temp:
        staging = Path(temp) / "catalog"
        staging.mkdir()
        for items in groups.values():
            _write_range(items, staging, previous, changes, archive, counts)
        _write_catalog_readmes(staging)
        generate_catalog_readme(
            staging, title="Webdyn Production Definitions Library (`production/`)"
        )
        write_production_machine_catalog(staging)
        if ensure_local_output_path(output) != output or output.exists():
            raise FileExistsError(f"Output appeared during generation: {output}")
        staging.rename(output)
    return counts


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--baseline", type=Path, required=True, help="Existing local production catalog"
    )
    parser.add_argument("--output", type=Path, required=True, help="New local output directory")
    parser.add_argument(
        "--overrides", type=Path, help="Certified local CSVs in the categorized layout"
    )
    parser.add_argument(
        "--range-categories", type=Path, help="JSON mapping Manufacturer/Range to a category"
    )
    parser.add_argument(
        "--sources",
        type=Path,
        help="Local snapshot of the canonical sources/ archive for README links",
    )
    args = parser.parse_args(argv)
    try:
        counts = rebuild_production(
            args.baseline,
            args.output,
            overrides=args.overrides,
            range_categories=args.range_categories,
            sources=args.sources,
        )
    except (OSError, ValueError, csv.Error) as error:
        print(f"[FAIL] {error}", file=sys.stderr)
        return 1
    print(
        f"[DONE] {counts.pairs} pairs; {counts.overrides} source overrides; "
        f"{counts.archived_source_ranges} ranges with archived source links; "
        f"{counts.legacy_inis_preserved} legacy INIs preserved; "
        f"{counts.sunpm_only_registers} SunPM-only registers"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
