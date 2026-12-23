"""Build the local per-equipment PNG collection with the Web Studio renderer."""

from __future__ import annotations

import os
import sys
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if __package__ in (None, ""):
    sys.path.insert(0, str(ROOT))

from DefFileGenerator.io_utils import staged_text_output  # noqa: E402
from DefFileGenerator.wiring_illustrations import (  # noqa: E402
    TCP_VENDORS,
    VENDOR_NOTES,
    _detect_transport,
    _normalize_key,
    render,
    safe_name,
)

# Keep the script's original import surface for existing automation.
__all__ = [
    "TCP_VENDORS",
    "VENDOR_NOTES",
    "_detect_transport",
    "_normalize_key",
    "render",
    "safe_name",
]

PRODUCTION = ROOT / "production"
CATALOG = ROOT / "catalog"
OUTPUT = ROOT / "docs" / "images" / "ranges"


def _render_job(args: tuple[Path, Path, Path]) -> None:
    render(args[0], args[1], production_root=args[2])


def main() -> int:
    OUTPUT.mkdir(parents=True, exist_ok=True)
    prod_files = sorted(PRODUCTION.glob("*/*/WebdynSunPM/*.csv"))
    cat_files = sorted(CATALOG.glob("*/*.csv")) if CATALOG.is_dir() else []

    expected_names: set[str] = set()
    jobs: list[tuple[Path, Path, Path]] = []
    index: list[str] = [
        "# Per-Range Wiring Overview Illustrations",
        "",
        (
            f"Deterministic topology and cabling-overview PNGs for all **{len(prod_files) + len(cat_files)}** "
            f"certified equipment definitions (**{len(prod_files)}** `production/` + **{len(cat_files)}** `catalog/`). "
            "They distinguish **Modbus TCP (:502)**, **Modbus RTU RS-485**, and "
            "**Environmental Sensor RS-485 + DC PSU** topologies and surface verified vendor "
            "commissioning hints. They are not a substitute for the official manufacturer "
            "terminal pinout manual; each image repeats that warning."
        ),
        "",
        "For high-resolution 2800×1640 CAD pinout plates (21 sheets), see "
        "[wiring guide](https://github.com/Cylae/DefFileGenerator/blob/main/docs/wiring-guide.md).",
        "",
    ]

    for csv_path in prod_files:
        relative = csv_path.relative_to(PRODUCTION)
        filename = safe_name(relative)
        expected_names.add(filename)
        jobs.append((csv_path, OUTPUT / filename, PRODUCTION))
        index.append(f"- [{relative.as_posix()}](./{filename})")

    for csv_path in cat_files:
        relative = Path("catalog") / csv_path.relative_to(CATALOG)
        filename = safe_name(relative)
        expected_names.add(filename)
        jobs.append((csv_path, OUTPUT / filename, ROOT))
        index.append(f"- [{relative.as_posix()}](./{filename})")

    workers = min(8, os.cpu_count() or 4)
    with ProcessPoolExecutor(max_workers=workers) as pool:
        for _ in pool.map(_render_job, jobs, chunksize=16):
            pass

    # Remove any orphaned PNGs so exact 1-to-1 bijection with production/ + catalog/ is guaranteed.
    removed = 0
    for existing in OUTPUT.glob("*.png"):
        if existing.name not in expected_names:
            existing.unlink()
            removed += 1

    with staged_text_output(OUTPUT / "README.md") as stream:
        stream.write("\n".join(index) + "\n")
    print(
        f"Generated {len(jobs)} wiring-overview illustrations ({len(prod_files)} production + {len(cat_files)} catalog) "
        f"in {OUTPUT} (removed {removed} orphan PNGs)"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
