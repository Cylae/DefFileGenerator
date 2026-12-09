#!/usr/bin/env python3
"""
CLI Tool: Validate Definition Files against Production 5-Pillar Standards.

Usage:
    python scripts/validate_production.py [file_or_directory]
    Default: validates the entire `production/` directory.
"""

import argparse
import sys
from pathlib import Path

WORKSPACE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(WORKSPACE_DIR))

from DefFileGenerator.def_gen import Generator  # noqa: E402
from DefFileGenerator.io_utils import iter_definition_csvs  # noqa: E402
from DefFileGenerator.production_governor import verify_file_pillars  # noqa: E402
from DefFileGenerator.webdynsun_ini import verify_webdynsun_ini  # noqa: E402


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("target", nargs="?", type=Path, default=WORKSPACE_DIR / "production")
    parser.add_argument(
        "--check-layout", action="store_true", help="Require the categorized production layout"
    )
    args = parser.parse_args()
    target = args.target

    if not target.exists():
        print(f"ERROR: Target '{target}' does not exist.")
        sys.exit(1)

    files_to_check: list[Path] = []
    if target.is_file():
        files_to_check.append(target)
    else:
        files_to_check = iter_definition_csvs(target)

    if args.check_layout and not target.is_dir():
        parser.error("--check-layout requires a production directory")

    print("=" * 80)
    print(f"APOLLO PRODUCTION 5-PILLAR VERIFIER: {len(files_to_check)} file(s)")
    print("=" * 80)

    passed_count = 0
    failed_files: list[tuple[Path, list[str]]] = []

    if not files_to_check:
        print(f"ERROR: No definition CSV files found under '{target}'.")
        sys.exit(1)

    gen = Generator()
    expected_inis: set[Path] = set()
    checked_ranges: set[Path] = set()
    for idx, f in enumerate(files_to_check, 1):
        is_valid, issues = verify_file_pillars(f, generator=gen, strict_crlf=True)
        if target.is_dir():
            if f.parent.name != "WebdynSunPM":
                is_valid = False
                issues.append(f"Expected CSV inside WebdynSunPM/ subfolder, found: {f.parent}")
                rng_dir = f.parent
            else:
                rng_dir = f.parent.parent
            ini_file = rng_dir / "WebdynSun" / f.with_suffix(".ini").name
            expected_inis.add(ini_file)
            if args.check_layout:
                if len(f.relative_to(target).parts) != 5:
                    issues.append("Expected <Manufacturer>/<Category>/<Range>/WebdynSunPM/<file>")
                elif rng_dir not in checked_ranges:
                    checked_ranges.add(rng_dir)
                    for directory in (rng_dir, rng_dir.parent, rng_dir.parent.parent):
                        if not (directory / "README.md").is_file():
                            issues.append(f"Missing README.md: {directory}")
                    if not (rng_dir / "VERSIONS.json").is_file():
                        issues.append(f"Missing VERSIONS.json: {rng_dir}")
            if not ini_file.is_file():
                is_valid = False
                issues.append(f"Missing companion WebdynSun .ini file: {ini_file}")
            else:
                ini_ok, ini_issues = verify_webdynsun_ini(ini_file)
                if not ini_ok:
                    is_valid = False
                    issues.extend(ini_issues)
        if is_valid and not issues:
            passed_count += 1
            print(f"[{idx:03d}/{len(files_to_check)}] PASS: {f.name}")
        else:
            failed_files.append((f, issues))
            print(f"[{idx:03d}/{len(files_to_check)}] FAIL: {f.name}")
            for iss in issues:
                print(f"    -> {iss}")

    print("\n" + "=" * 80)
    print(f"Passed : {passed_count} / {len(files_to_check)}")
    print(f"Failed : {len(failed_files)} / {len(files_to_check)}")
    print("=" * 80)

    orphan_inis = set(target.rglob("*.ini")) - expected_inis if args.check_layout else set()
    for orphan in sorted(orphan_inis):
        print(f"ERROR: Orphan WebdynSun INI: {orphan}")
    if failed_files or orphan_inis:
        sys.exit(1)
    else:
        print("ALL PRODUCTION FILES COMPLY WITH THE 5 PILLARS (PASS 100%)")


if __name__ == "__main__":
    main()
