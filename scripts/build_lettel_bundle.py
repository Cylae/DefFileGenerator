"""Build and verify a single Lettel monitoring archive without editing production."""

import argparse
import csv
import hashlib
import json
import ssl
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

import httpx

from DefFileGenerator.virtual_lab.modbus_sim import verify_definition_loopback
from scripts import generate_lettel as map4
from scripts import generate_lettel_mct as mct
from scripts import generate_lettel_mcx as mcx


def fetch_tables(folder: Path) -> None:
    """Download only pinned inputs needed by the two meter generators."""
    tables = json.loads(mcx.SOURCES.read_bytes())
    stems = [s for s, _, _ in mcx.TABLES.values()] + [s.lower() for s in mct.FAMILIES]
    folder.mkdir(parents=True, exist_ok=True)
    with httpx.Client(verify=ssl.create_default_context(), timeout=30) as client:
        for stem in stems:
            name = stem + "_table_modbus_fr.pdf"
            meta = tables[name]
            path = folder / name
            if path.exists():
                raw = path.read_bytes()
            else:
                if not meta["url"].startswith("https://lettel.com/wp-content/uploads/"):
                    raise ValueError(name)
                with client.stream("GET", meta["url"]) as response:
                    response.raise_for_status()
                    data = bytearray()
                    for chunk in response.iter_bytes(65536):
                        data.extend(chunk)
                        if len(data) > 25 * 1024 * 1024:
                            raise ValueError(name)
                    raw = bytes(data)
            if hashlib.sha256(raw).hexdigest() != meta["sha256"]:
                raise ValueError(f"Unexpected PDF hash: {name}")
            if not path.exists():
                with TemporaryDirectory(dir=folder) as temp:
                    tmp = Path(temp) / name
                    tmp.write_bytes(raw)
                    path.hardlink_to(tmp)


def verify_pair(profile: Path, ini: Path) -> int:
    with profile.open(encoding="utf-8", newline="") as stream:
        header, *rows = csv.reader(stream, delimiter=";")
    if header[2] != "Lettel" or not rows or any(row[10] != "4" for row in rows):
        raise ValueError(f"Expected monitoring only: {profile.name}")
    result = verify_definition_loopback(profile, ini, max_registers=None, skip_non_numeric=False)
    if (
        not result["passed"]
        or result["csv_signals_verified"] != len(rows)
        or result["ini_signals_verified"] != len(rows)
    ):
        raise ValueError(f"Partial loopback for {profile.name}: {result}")
    return len(rows)


def build(sources: Path, output: Path) -> dict[str, int]:
    if output.exists() or output.is_symlink():
        raise FileExistsError(output)
    output.parent.mkdir(exist_ok=True, parents=True)
    with TemporaryDirectory(dir=output.parent) as temp:
        root = Path(temp)
        map4.generate(root / "map")
        mct.generate(sources, root / "mct")
        mcx.generate(sources, root / "mcx")
        counts = {}
        archive = root / "monitoring.zip"
        with ZipFile(archive, "w", compression=ZIP_DEFLATED) as z:
            for profile in sorted(root.glob("*/Lettel/*/WebdynSunPM/*.csv")):
                model = profile.parent.parent.name
                if model in counts:
                    raise ValueError(f"Duplicate model {model}")
                ini = profile.parent.parent / "WebdynSun" / profile.with_suffix(".ini").name
                counts[model] = verify_pair(profile, ini)
                for file in (profile, ini):
                    z.write(file, file.relative_to(profile.parents[3]))
            if len(counts) != 21:
                raise ValueError(f"Incomplete Lettel set: {counts}")
            z.writestr("Lettel/counts.json", json.dumps(counts, indent=2))
            z.write(Path(__file__).resolve().parents[1] / "docs/lettel.md", "Lettel/README.md")
            z.write(mcx.SOURCES, "Lettel/sources.json")
        with ZipFile(archive) as check:
            if check.testzip() is not None:
                raise ValueError("Invalid archive")
        output.hardlink_to(archive)
        return counts


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sources", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--fetch", action="store_true")
    args = parser.parse_args()
    if args.fetch:
        fetch_tables(args.sources)
    print(build(args.sources, args.output))
