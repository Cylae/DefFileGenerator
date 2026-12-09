#!/usr/bin/env python3
"""Generate a comprehensive README.md and CATALOG.json index for the production/ directory."""

import argparse
import csv
import json
import sys
from collections import defaultdict
from pathlib import Path

WORKSPACE_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(WORKSPACE_ROOT))

from DefFileGenerator.io_utils import iter_definition_csvs, staged_text_output  # noqa: E402
from DefFileGenerator.versioning import generate_catalog_readme  # noqa: E402


def write_production_machine_catalog(prod_dir: Path) -> Path:
    """Write deterministic production/CATALOG.json indexing certified WebdynSunPM definitions."""
    csv_files = iter_definition_csvs(prod_dir)
    prefixes: dict[str, int] = defaultdict(int)
    manufacturers: dict[str, int] = defaultdict(int)
    items: list[dict[str, object]] = []

    for csv_path in csv_files:
        rel_path = csv_path.relative_to(prod_dir).as_posix()
        rel_parts = csv_path.relative_to(prod_dir).parts
        prefix = csv_path.name.split("_", 1)[0]
        mfg = rel_parts[0] if len(rel_parts) >= 3 else "Unknown"
        model = rel_parts[1] if len(rel_parts) >= 3 else csv_path.stem
        with open(csv_path, encoding="utf-8-sig", errors="replace", newline="") as handle:
            reader = csv.reader(handle, delimiter=";")
            header = next(reader, [])
            reg_count = sum(1 for row in reader if row and any(cell.strip() for cell in row))
        category = header[1].strip() if len(header) > 1 else ""
        if len(rel_parts) == 5 and csv_path.parent.name == "WebdynSunPM":
            category, model = rel_parts[1:3]
        prefixes[prefix] += 1
        manufacturers[mfg] += 1
        items.append(
            {
                "filename": csv_path.name,
                "path": rel_path,
                "prefix": prefix,
                "manufacturer": mfg,
                "category": category,
                "model": model,
                "registers": reg_count,
                "size_bytes": csv_path.stat().st_size,
            }
        )

    items.sort(key=lambda item: (str(item["manufacturer"]).lower(), str(item["filename"]).lower()))
    payload = {
        "total_files": len(items),
        "prefixes": dict(sorted(prefixes.items())),
        "manufacturers_count": len(manufacturers),
        "manufacturers": dict(
            sorted(manufacturers.items(), key=lambda kv: (-kv[1], kv[0].lower()))
        ),
        "items": items,
        "definitions": items,
    }
    out_file = prod_dir / "CATALOG.json"
    with staged_text_output(str(out_file), encoding="utf-8") as handle:
        json.dump(payload, handle, indent=2, ensure_ascii=False)
        handle.write("\n")
    return out_file


def generate_catalog() -> None:
    prod_dir = WORKSPACE_ROOT / "production"
    readme_out = generate_catalog_readme(
        prod_dir, title="Webdyn Production Definitions Library (`production/`)"
    )
    json_out = write_production_machine_catalog(prod_dir)
    print(f"Catalog successfully written to {readme_out} and {json_out}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--production", action="store_true", help="Refresh production/CATALOG.json and README.md."
    )
    args = parser.parse_args()
    generate_catalog()
