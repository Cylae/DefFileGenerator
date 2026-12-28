"""Regenerate both gateway formats into a reproducible ZIP, verifying every live pair.

Published SunPM register rows are the inputs for the legacy catalog. A source
manual is not implied by replay. Refuse drift from any published CSV, INI or
digest. Provide separate lossless Classic 64-bit variants where representable.
"""

from __future__ import annotations

import csv
import hashlib
import io
import json
import sys
import tempfile
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from DefFileGenerator.catalog_service import resolve_companion_ini_path  # noqa: E402
from DefFileGenerator.def_gen import _PLACEHOLDER_NAME, Generator  # noqa: E402
from DefFileGenerator.io_utils import iter_definition_csvs, staged_bytes_output  # noqa: E402
from DefFileGenerator.production_governor import verify_file_pillars  # noqa: E402
from DefFileGenerator.webdynsun_ini import (  # noqa: E402
    convert_sunpm_csv_to_webdynsun_ini,
    read_split_metadata,
    render_webdynsun_ini_from_rows,
    verify_webdynsun_ini,
)

_FIELDS = ("Info1", "Info2", "Info3", "Info4", "Name", "Tag", "CoefA", "CoefB", "Unit", "Action")


def render_sunpm(header: list[str], rows: list[list[str]]) -> bytes:
    """Serialize already-normalized registers without inferring access or tags again."""
    stream = io.StringIO(newline="")
    if not rows or not Generator.valid_definition_header(header):
        raise ValueError("Empty or invalid SunPM map")
    registers = (dict(zip(_FIELDS, row[1:], strict=True)) for row in rows)
    if not Generator.write_output_csv(
        stream,
        registers,
        manufacturer=header[2],
        model=header[3],
        category=header[1],
        protocol=header[0],
        forced_write=header[4],
    ):
        raise ValueError("SunPM regeneration failed")
    return stream.getvalue().encode("utf-8")


def _add(archive: ZipFile, name: str, data: bytes) -> None:
    # ZipInfo uses a fixed epoch. Do not copy machine-specific dates or permission bits.
    info = ZipInfo(name)
    info.create_system = 3
    info.external_attr = 0o100644 << 16
    archive.writestr(info, data, compress_type=ZIP_DEFLATED)


def _check_path(path: Path, folder: Path) -> None:
    if path.resolve() != path or not path.is_relative_to(folder) or not path.is_file():
        raise ValueError(f"Missing or redirected catalog file: {path}")


def _rebuild_pair(
    root: Path,
    source: Path,
    archive: ZipFile,
    written: set[Path],
    generator: Generator,
    scratch: Path,
) -> dict[str, object]:
    library = root / source.relative_to(root).parts[0]
    _check_path(source, library)
    target = resolve_companion_ini_path(source)
    _check_path(target, library)
    ok, problems = verify_file_pillars(source, strict_crlf=True, generator=generator)
    if not ok:
        raise ValueError(f"{source}: {problems[:3]}")
    valid, errors = verify_webdynsun_ini(target)
    if not valid:
        raise ValueError(f"{target}: {errors[:3]}")
    with source.open(encoding="utf-8", newline="") as stream:
        header, *rows = csv.reader(stream, delimiter=";", strict=True)
    if any(_PLACEHOLDER_NAME.fullmatch(row[5].strip()) for row in rows):
        raise ValueError(f"Reserved register in {source}")
    csv_bytes = render_sunpm(header, rows)
    classic, omissions = render_webdynsun_ini_from_rows(rows)
    ini_bytes = classic.encode("utf-8")
    files = {source: csv_bytes, target: ini_bytes}
    report = generator.validate_csv_text_detailed(csv_bytes.decode(), strict=True)
    if not report.is_valid:
        raise ValueError(f"Invalid regenerated map: {source}")
    overlaps = [issue.line for issue in report.issues if issue.code == "ADDRESS_OVERLAP"]
    record: dict[str, object] = {
        "csv": source.relative_to(root).as_posix(),
        "ini": target.relative_to(root).as_posix(),
        "rows": len(rows),
        "classic_omissions": omissions,
        "overlap_lines": overlaps,
        "zero_factor_lines": [i for i, row in enumerate(rows, 2) if float(row[7]) == 0],
    }
    if library.name == "production":
        folder = source.parents[1]
        ledger = folder / "VERSIONS.json"
        _check_path(ledger, library)
        metadata = ledger.read_bytes()
        entries = json.loads(metadata)["files"]
        for path, data in files.items():
            entry = entries[path.relative_to(folder).as_posix()]
            if entry["sha256"] != hashlib.sha256(data).hexdigest() or entry["size_bytes"] != len(
                data
            ):
                raise ValueError(f"Version mismatch: {path}")
        if ledger not in written:
            check_indexed_files(ledger, library, metadata)
            _add(archive, ledger.relative_to(root).as_posix(), metadata)
            written.add(ledger)
    for path, data in files.items():
        # Shared indexed INIs must match every contributing CSV independently.
        if path.read_bytes() != data:
            raise ValueError(f"Regeneration differs from published bytes: {path}")
        record[path.suffix[1:] + "_sha256"] = hashlib.sha256(data).hexdigest()
        if path not in written:
            _add(archive, path.relative_to(root).as_posix(), data)
            written.add(path)

    if omissions and not overlaps:
        _, skipped = render_webdynsun_ini_from_rows(rows, split_64bit=True)
        if not skipped:
            split = scratch / "paired.ini"
            ok, skipped = convert_sunpm_csv_to_webdynsun_ini(source, split, split_64bit=True)
            data = split.read_bytes()
            if not ok or skipped or not read_split_metadata(data.decode()):
                raise ValueError(f"Incomplete 64-bit variant: {source}")
            name = "classic-split64/" + target.relative_to(root).as_posix()
            _add(archive, name, data)
            record["split64_ini"] = name
            record["split64_sha256"] = hashlib.sha256(data).hexdigest()
    return record


def check_indexed_files(index: Path, folder: Path, data: bytes) -> list[Path]:
    """Check all declared artifacts, including shared INIs and deleted entries."""
    metadata = json.loads(data)
    if index.name == "VERSIONS.json":
        groups = [metadata["files"]]
    else:
        groups = [model["files"] for model in metadata["models"]]
    paths = []
    for group in groups:
        for name, entry in group.items():
            path = index.parent / name
            _check_path(path, folder)
            if path.relative_to(index.parent).as_posix() != name:
                raise ValueError(f"Non-canonical indexed path: {name}")
            content = path.read_bytes()
            digest = entry if isinstance(entry, str) else entry["sha256"]
            if hashlib.sha256(content).hexdigest() != digest or (
                isinstance(entry, dict) and len(content) != entry["size_bytes"]
            ):
                raise ValueError(f"Index integrity mismatch: {path}")
            paths.append(path)
    return paths


def rebuild(root: Path) -> Path:
    """Fail closed on inventory, format, digest or parity errors before replacing the ZIP."""
    root = root.resolve()
    output = root / "generated_definitions" / "webdyn-definitions.zip"
    if output.resolve() != output:
        raise ValueError("Redirected rebuild destination")
    generator = Generator()
    written: set[Path] = set()
    records = []
    with (
        tempfile.TemporaryDirectory() as tmp,
        staged_bytes_output(output) as stream,
        ZipFile(stream, "w") as archive,
    ):
        for folder in (root / "production", root / "catalog"):
            if folder.resolve() != folder:
                raise ValueError(f"Redirected definition root: {folder}")
            csvs = iter_definition_csvs(folder)
            if not csvs:
                raise ValueError(f"Empty catalog: {folder}")
            if folder.name == "production":
                index = folder / "CATALOG.json"
                _check_path(index, folder)
                data = index.read_bytes()
                items = json.loads(data)["items"]
                if len(items) != len(csvs) or {i["path"] for i in items} != {
                    p.relative_to(folder).as_posix() for p in csvs
                }:
                    raise ValueError("Production catalog inventory mismatch")
                metadata_by_path = {folder / item["path"]: item for item in items}
                _add(archive, "production/CATALOG.json", data)
            else:
                indexed: list[Path] = []
                indexed_inis: set[Path] = set()
                for index in sorted(folder.glob("*/definitions.index.json")):
                    _check_path(index, folder)
                    data = index.read_bytes()
                    for path in check_indexed_files(index, folder, data):
                        if path.suffix == ".csv":
                            indexed.append(path)
                        elif path.suffix == ".ini":
                            indexed_inis.add(path)
                    _add(archive, index.relative_to(root).as_posix(), data)
                if sorted(indexed) != sorted(csvs) or indexed_inis != {
                    resolve_companion_ini_path(p) for p in csvs
                }:
                    raise ValueError("Supplementary catalog inventory mismatch")
            for source in csvs:
                record = _rebuild_pair(root, source, archive, written, generator, Path(tmp))
                if folder.name == "production":
                    info = metadata_by_path[source]
                    if (
                        info["registers"] != record["rows"]
                        or info["size_bytes"] != source.stat().st_size
                    ):
                        raise ValueError(f"Stale production catalog metadata: {source}")
                records.append(record)
            # The discovery helper intentionally prunes external links. Also
            # check the physical inventory so no definition silently disappears.
            for path in folder.rglob("*"):
                if (
                    path.suffix.casefold() in {".csv", ".ini"} or path.name == "VERSIONS.json"
                ) and path not in written:
                    raise ValueError(f"Orphan or unsafe definition: {path}")
        _add(
            archive,
            "rebuild-report.json",
            (json.dumps(records, indent=2, ensure_ascii=False) + "\n").encode(),
        )
    return output


if __name__ == "__main__":
    result = rebuild(ROOT)
    with ZipFile(result) as bundle:
        names = bundle.namelist()
        print(
            f"{result} | {sum(n.endswith('.csv') for n in names)} CSV | "
            f"{sum(n.endswith('.ini') and not n.startswith('classic-split64/') for n in names)} INI | "
            f"{sum(n.startswith('classic-split64/') for n in names)} split64 variants"
        )
