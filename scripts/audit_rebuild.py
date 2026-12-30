"""Independently reconcile Classic request offsets and coefficients with SunPM maps."""

import csv
import hashlib
import json
import sys
from collections import Counter
from decimal import Decimal
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from DefFileGenerator.catalog_service import (  # noqa: E402
    deployment_warning,
    resolve_companion_ini_path,
)
from DefFileGenerator.def_gen import Generator  # noqa: E402
from DefFileGenerator.webdynsun_ini import (  # noqa: E402
    render_webdynsun_ini_from_rows,
    sanitize_ini_field,
)
from scripts.rebuild_definitions import _check_path, check_indexed_files  # noqa: E402


def reconcile(sunpm: str, classic: str) -> tuple[int, int]:
    types = {
        "BITS": 1,
        "U8": 2,
        "I8": 2,
        "I16": 3,
        "U16": 3,
        "U16_B": 4,
        "U32": 5,
        "I32": 5,
        "U32_W": 6,
        "I32_W": 6,
        "F32": 7,
        "F32_W": 8,
        "STRING": 9,
        "RAW": 9,
    }
    expected = Counter()
    for row in list(csv.reader(sunpm.splitlines(), delimiter=";"))[1:]:
        kind = row[3]
        if row[4] == "CDAB" and kind in {"F32", "I32", "U32"}:
            kind += "_W"
        signed = 1 if kind.startswith(("I", "F")) else 2
        fc = int(row[1])
        address = list(map(int, row[2].split("_")))
        if kind == "BITS" and fc in {1, 2}:
            address[0] += address[1]
        action = int(row[10])
        if action in {9, 10}:
            action = 8
        elif action in {3, 5, 6, 7, 11, 12}:
            action = 4
        expected[
            fc,
            address[0],
            sanitize_ini_field(row[5]),
            sanitize_ini_field(row[9]),
            action,
            action == 1 and fc in {1, 3},
            (address[1] + 1) // 2 if kind in {"STRING", "RAW"} else None,
            types.get(kind, 0),
            signed,
            Decimal(row[7]),
            Decimal(row[8]),
        ] += 1
    requests = {}
    actual = Counter()
    for line in classic.splitlines():
        if not line[:1].isdigit():
            continue
        row = line.split(";")
        if len(row) == 10:
            if row[0] in requests or row[6] != "1" or row[7] != ("1" if int(row[3]) else "2"):
                raise ValueError(f"Invalid Classic request: {line}")
            requests[row[0]] = int(row[2]), int(row[4]), int(row[5]), int(row[3])
        else:
            fc, start, count, write_fc = requests[row[1]]
            kind_id = int(row[3])
            width = count if kind_id == 9 else 2 if kind_id in {5, 6, 7, 8} else 1
            if int(row[5]) < 1 or int(row[5]) - 1 + width > count:
                raise ValueError(f"Variable exceeds Classic request: {line}")
            if write_fc and (
                width != count or write_fc != (5 if fc == 1 else 6 if count == 1 else 16)
            ):
                raise ValueError(f"Invalid Classic write scope: {line}")
            actual[
                fc,
                start + int(row[5]) - 1,
                row[2],
                row[10],
                int(row[11]),
                bool(write_fc),
                width if kind_id == 9 else None,
                kind_id,
                int(row[4]),
                Decimal(row[8]),
                Decimal(row[9]),
            ] += 1
    return (expected - actual).total(), (actual - expected).total()


def verify_inventory(root: Path, archive: ZipFile, rows: list[dict]) -> None:
    """Establish inventory from live files, never from a self-reported ZIP alone."""
    names = archive.namelist()
    expected = {"rebuild-report.json"}
    pairs = {}
    for library in (root / "production", root / "catalog"):
        if not library.is_dir() or library.resolve() != library:
            raise ValueError(f"Missing or redirected library: {library}")
        for path in library.rglob("*"):
            if path.suffix.lower() not in {".csv", ".ini"} and path.name not in {
                "CATALOG.json",
                "definitions.index.json",
                "VERSIONS.json",
            }:
                continue
            _check_path(path, library)
            name = path.relative_to(root).as_posix()
            expected.add(name)
            content = path.read_bytes()
            if name not in archive.NameToInfo or archive.read(name) != content:
                raise ValueError(f"Missing or altered archive entry: {name}")
            if path.name in {"definitions.index.json", "VERSIONS.json"}:
                check_indexed_files(path, library, content)
            if path.suffix.lower() == ".csv":
                pairs[name] = resolve_companion_ini_path(path).relative_to(root).as_posix()
    if not pairs or len(rows) != len(pairs) or {i["csv"]: i["ini"] for i in rows} != pairs:
        raise ValueError("Rebuild report inventory mismatch")
    if set(pairs.values()) != {s for s in expected if s.endswith(".ini")}:
        raise ValueError("Unpaired Classic file")
    expected.update(i["split64_ini"] for i in rows if "split64_ini" in i)
    if len(names) != len(expected) or set(names) != expected:
        raise ValueError("Unexpected, duplicate or missing archive members")


def verify_record(archive: ZipFile, item: dict, generator: Generator) -> list[list[str]]:
    """Recompute all reported diagnostics and bind omissions to actual omitted rows."""
    source = archive.read(item["csv"])
    classic = archive.read(item["ini"])
    text = source.decode()
    data = list(csv.reader(text.splitlines(), delimiter=";", strict=True))[1:]
    report = generator.validate_csv_text_detailed(text, strict=True)
    overlaps = [issue.line for issue in report.issues if issue.code == "ADDRESS_OVERLAP"]
    rendered, skipped = render_webdynsun_ini_from_rows(data)
    if (
        not report.is_valid
        or rendered.encode() != classic
        or any(
            item.get(key) != value
            for key, value in {
                "csv_sha256": hashlib.sha256(source).hexdigest(),
                "ini_sha256": hashlib.sha256(classic).hexdigest(),
                "classic_omissions": skipped,
                "rows": len(data),
                "zero_factor_lines": [i for i, r in enumerate(data, 2) if float(r[7]) == 0],
                "overlap_lines": overlaps,
            }.items()
        )
    ):
        raise ValueError(f"Rebuild report or Classic content mismatch: {item['csv']}")
    if skipped and not overlaps:
        split, remaining = render_webdynsun_ini_from_rows(data, split_64bit=True)
        if not remaining:
            name = "classic-split64/" + item["ini"]
            if (
                item.get("split64_ini") != name
                or archive.read(name) != split.encode()
                or item.get("split64_sha256") != hashlib.sha256(split.encode()).hexdigest()
            ):
                raise ValueError(f"Missing or altered split64 variant: {name}")
            return data
    if "split64_ini" in item or "split64_sha256" in item:
        raise ValueError(f"Unexpected split64 variant: {item['csv']}")
    return data


def audit(folder: Path) -> None:
    with ZipFile(folder / "webdyn-definitions.zip") as archive:
        rows = json.loads(archive.read("rebuild-report.json"))
        verify_inventory(folder.parent.resolve(), archive, rows)
        generator = Generator()
        manifest = json.loads((folder.parent / "sources/MANIFEST.json").read_text(encoding="utf8"))
        links: dict[str, list[str]] = {}
        for doc in manifest["documents"]:
            path = (folder.parent / doc["relative_path"]).resolve()
            if not path.is_relative_to((folder.parent / "sources").resolve()):
                raise ValueError(f"Unexpected source location: {path}")
            if hashlib.sha256(path.read_bytes()).hexdigest() != doc["sha256"]:
                raise ValueError(f"Archived source changed: {path}")
            for name in doc["definitions_generated"]:
                links.setdefault(name, []).append(doc["relative_path"])
        for item in rows:
            item["manifest_links"] = links.get(Path(item["csv"]).name, [])
            data = verify_record(archive, item, generator)
            item["inactive_rows"] = sum(r[10] == "0" for r in data)
            item["warning"] = deployment_warning(Path(item["csv"]).name)
            item["order_review"] = [
                i for i, r in enumerate(data, 2) if r[4] in {"CDAB", "BADC", "DCBA"}
            ]
            item["scale_reference_lines"] = [
                i for i, r in enumerate(data, 2) if r[4].endswith("_SF")
            ]
            missing, extra = reconcile(
                archive.read(item["csv"]).decode(), archive.read(item["ini"]).decode()
            )
            item["unmatched_csv"] = missing
            item["unmatched_ini"] = extra
        (folder / "audit.json").write_text(json.dumps(rows, indent=2), encoding="utf8")
        with (folder / "review.csv").open("w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream, delimiter=";")
            writer.writerow(
                [
                    "SunPM",
                    "Classic",
                    "Warning",
                    "Inactive (Action 0)",
                    "Registers",
                    "Manifest links",
                    "Zero factors",
                    "Shared addresses",
                    "Scale references",
                    "Explicit order",
                    "Classic omissions",
                    "Alternative Classic",
                    "Unexpected Classic rows",
                ]
            )
            for item in rows:
                writer.writerow(
                    [
                        item["csv"],
                        item["ini"],
                        item["warning"],
                        item["inactive_rows"],
                        item["rows"],
                        len(item["manifest_links"]),
                        len(item["zero_factor_lines"]),
                        len(item["overlap_lines"]),
                        len(item["scale_reference_lines"]),
                        len(item["order_review"]),
                        len(item["classic_omissions"]),
                        item.get("split64_ini", ""),
                        item["unmatched_ini"],
                    ]
                )
        for key in ("rows", "unmatched_csv", "unmatched_ini"):
            print(key, sum(r[key] for r in rows))
        print("omissions", sum(len(r["classic_omissions"]) for r in rows))
        for key in (
            "manifest_links",
            "order_review",
            "scale_reference_lines",
            "overlap_lines",
            "zero_factor_lines",
            "classic_omissions",
        ):
            print(key, sum(bool(r[key]) for r in rows), sum(len(r[key]) for r in rows))
        failures = [
            r["csv"]
            for r in rows
            if r["unmatched_ini"] or r["unmatched_csv"] != len(r["classic_omissions"])
        ]
        if failures:
            raise ValueError(
                f"Unexplained Classic discrepancies in {len(failures)} maps: {failures[:3]}"
            )


if __name__ == "__main__":
    audit(ROOT / "generated_definitions")
