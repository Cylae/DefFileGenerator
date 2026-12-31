#!/usr/bin/env python3
"""True 4-tier deterministic regeneration & verification across all definition artifacts.

Tiers covered:
  1. Direct-to-production source-driven vendor engines (6 map engines + FoxESS + Lufft + Delta + Fronius + Victron + Mars)
  2. Complete production/ (996) & catalog/ (24) canonical SunPM CSV + Classic INI re-serialization
  3. Trial candidates (scripts/build_candidates.py -> 14 CSV + 14 INI)
  4. Stage-2 reviewed paired profiles (profiles/*.json -> PM + Classic double-pass rendering)
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import shutil
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from DefFileGenerator.catalog_service import resolve_companion_ini_path  # noqa: E402
from DefFileGenerator.core.paired_domain import plan_points  # noqa: E402
from DefFileGenerator.core.paired_render import render_pair  # noqa: E402
from DefFileGenerator.core.paired_source import load_profile  # noqa: E402
from DefFileGenerator.io_utils import (  # noqa: E402
    iter_definition_csvs,
    staged_bytes_output,
)
from DefFileGenerator.vendors.delta_maps import DeltaMapEngine  # noqa: E402
from DefFileGenerator.vendors.drives_pumps_maps import DrivesPumpsEngine  # noqa: E402
from DefFileGenerator.vendors.foxess import generate_all_foxess_ranges  # noqa: E402
from DefFileGenerator.vendors.fronius_maps import FroniusMapEngine  # noqa: E402
from DefFileGenerator.vendors.global_expansion_maps import GlobalExpansionEngine  # noqa: E402
from DefFileGenerator.vendors.hvac_sensors_maps import HvacSensorsEngine  # noqa: E402
from DefFileGenerator.vendors.io_evse_ups_maps import IoEvseUpsEngine  # noqa: E402
from DefFileGenerator.vendors.lufft import generate_lufft_definitions  # noqa: E402
from DefFileGenerator.vendors.mars import generate_mars_production_catalog  # noqa: E402
from DefFileGenerator.vendors.meters_pq_maps import MetersPqEngine  # noqa: E402
from DefFileGenerator.vendors.solar_bess_maps import SolarBessEngine  # noqa: E402
from DefFileGenerator.vendors.victron import VictronEngine  # noqa: E402
from DefFileGenerator.versioning import update_range_versions  # noqa: E402
from DefFileGenerator.webdynsun_ini import render_webdynsun_ini_from_rows  # noqa: E402
from scripts import build_candidates  # noqa: E402
from scripts.rebuild_definitions import render_sunpm  # noqa: E402

_FOXESS_SEED_RANGES = ("P3_H3_Pro", "R_Series", "R_V_H3plus_GmaxPlus")


def _sync_or_check_staged_csvs(
    staged_root: Path,
    prod_by_name: dict[str, Path],
    *,
    check_only: bool,
    label: str,
) -> tuple[int, int]:
    """Compare staged CSVs (and companion INIs) against production/ by exact filename."""
    checked = 0
    updated = 0
    for csv_path in sorted(staged_root.rglob("*.csv")):
        if csv_path.name not in prod_by_name:
            continue
        target_csv = prod_by_name[csv_path.name]
        checked += 1
        new_csv = csv_path.read_bytes()
        old_csv = target_csv.read_bytes()
        target_ini = resolve_companion_ini_path(target_csv)
        staged_ini = csv_path.parent.parent / "WebdynSun" / target_ini.name
        if not staged_ini.is_file():
            staged_ini = csv_path.with_suffix(".ini")
        if staged_ini.is_file():
            new_ini = staged_ini.read_bytes()
        else:
            with csv_path.open(encoding="utf-8", newline="") as fh:
                _, *rows = csv.reader(fh, delimiter=";", strict=True)
            classic_txt, _ = render_webdynsun_ini_from_rows(rows)
            new_ini = classic_txt.encode("utf-8")
        ini_missing = not target_ini.is_file()
        old_ini = b"" if ini_missing else target_ini.read_bytes()

        if new_csv != old_csv or ini_missing or new_ini != old_ini:
            if check_only:
                raise ValueError(
                    f"Tier 1 drift detected [{label}]: {target_csv.relative_to(ROOT).as_posix()}"
                )
            if new_csv != old_csv:
                with staged_bytes_output(target_csv) as fp:
                    fp.write(new_csv)
            if ini_missing or new_ini != old_ini:
                with staged_bytes_output(target_ini) as fp:
                    fp.write(new_ini)
            update_range_versions(target_csv.parents[1])
            updated += 1
    return checked, updated


def run_tier1_vendor_engines(root: Path, *, check_only: bool) -> dict[str, Any]:
    """Run or verify all direct-to-production source-driven vendor engines."""
    prod_root = root / "production"
    prod_by_name = {p.name: p for p in prod_root.rglob("WebdynSunPM/*.csv")}

    total_checked = 0
    total_updated = 0
    engine_counts: dict[str, int] = {}

    # Direct engines that match production/ 1:1 by folder layout
    direct_engines = [
        ("drives_pumps_maps", lambda out: DrivesPumpsEngine(root).generate_all(output_root=out)),
        ("hvac_sensors_maps", lambda out: HvacSensorsEngine(root).generate_all(output_root=out)),
        ("io_evse_ups_maps", lambda out: IoEvseUpsEngine(root).generate_all(output_root=out)),
        ("meters_pq_maps", lambda out: MetersPqEngine(root).generate_all(output_root=out)),
        ("solar_bess_maps", lambda out: SolarBessEngine(root).generate_all(output_root=out)),
        (
            "global_expansion_maps",
            lambda out: GlobalExpansionEngine(root).generate_all(output_root=out),
        ),
    ]

    with TemporaryDirectory(prefix="dfg_tier1_") as tmp:
        tmp_root = Path(tmp)

        for name, runner in direct_engines:
            out_dir = (tmp_root / name) if check_only else prod_root
            if check_only:
                out_dir.mkdir(parents=True, exist_ok=True)
            res = runner(out_dir)
            engine_counts[name] = len(res)
            if check_only:
                c, u = _sync_or_check_staged_csvs(
                    out_dir, prod_by_name, check_only=True, label=name
                )
            else:
                c, u = len(res), 0
            total_checked += c
            total_updated += u

        # FoxESS (9 canonical ranges; seed 3 consolidated ranges when checking in temp)
        if check_only:
            fox_stage = tmp_root / "foxess_stage"
            for rng in _FOXESS_SEED_RANGES:
                src_rng = prod_root / "FoxESS" / rng
                if src_rng.is_dir():
                    shutil.copytree(src_rng, fox_stage / "FoxESS" / rng)
            fox_res = generate_all_foxess_ranges([fox_stage])
            engine_counts["foxess"] = len(fox_res)
            c, u = _sync_or_check_staged_csvs(
                fox_stage, prod_by_name, check_only=True, label="foxess"
            )
        else:
            fox_res = generate_all_foxess_ranges([prod_root])
            engine_counts["foxess"] = len(fox_res)
            c, u = len(fox_res), 0
        total_checked += c
        total_updated += u

        # Lufft V37 (12 ranges) + multi-file engines whose outputs are mapped into production/
        lufft_pdf = root / "sources" / "Lufft" / "Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf"
        mars_xlsx = next((root / "sources" / "MarsRenewable").glob("*.xlsx"))
        staged_engines = [
            ("lufft", lambda out: generate_lufft_definitions(lufft_pdf, out)),
            ("delta_maps", lambda out: DeltaMapEngine().generate_all(root, output_root=out)),
            ("fronius_maps", lambda out: FroniusMapEngine().generate_all(root, output_root=out)),
            ("victron", lambda out: VictronEngine().generate_all(root, output_root=out)),
            ("mars", lambda out: generate_mars_production_catalog(mars_xlsx, out)),
        ]
        for name, runner in staged_engines:
            out_dir = tmp_root / name
            out_dir.mkdir(parents=True, exist_ok=True)
            runner(out_dir)
            c, u = _sync_or_check_staged_csvs(
                out_dir, prod_by_name, check_only=check_only, label=name
            )
            engine_counts[name] = c
            total_checked += c
            total_updated += u

    return {
        "engines": engine_counts,
        "checked_in_production": total_checked,
        "updated": total_updated,
    }


def run_tier2_catalog_reserialization(root: Path, *, check_only: bool) -> dict[str, Any]:
    """Deterministically re-serialize or verify all production/ and catalog/ CSV+INI pairs."""
    prod_root = root / "production"
    cat_root = root / "catalog"
    prod_csvs = iter_definition_csvs(prod_root)
    cat_csvs = iter_definition_csvs(cat_root)

    prod_updated = 0
    touched_ranges: set[Path] = set()
    for csv_path in prod_csvs:
        ini_path = resolve_companion_ini_path(csv_path)
        with csv_path.open(encoding="utf-8", newline="") as fh:
            header, *rows = csv.reader(fh, delimiter=";", strict=True)
        expected_csv = render_sunpm(header, rows)
        classic_txt, _ = render_webdynsun_ini_from_rows(rows)
        expected_ini = classic_txt.encode("utf-8")

        csv_changed = csv_path.read_bytes() != expected_csv
        ini_changed = (not ini_path.is_file()) or (ini_path.read_bytes() != expected_ini)
        if csv_changed or ini_changed:
            if check_only:
                raise ValueError(f"Tier 2 drift in {csv_path.relative_to(root).as_posix()}")
            if csv_changed:
                with staged_bytes_output(csv_path) as fp:
                    fp.write(expected_csv)
            if ini_changed:
                with staged_bytes_output(ini_path) as fp:
                    fp.write(expected_ini)
            touched_ranges.add(csv_path.parents[1])
            prod_updated += 1

    for range_dir in sorted(touched_ranges):
        update_range_versions(range_dir)

    for csv_path in cat_csvs:
        ini_path = resolve_companion_ini_path(csv_path)
        with csv_path.open(encoding="utf-8", newline="") as fh:
            header, *rows = csv.reader(fh, delimiter=";", strict=True)
        expected_csv = render_sunpm(header, rows)
        classic_txt, _ = render_webdynsun_ini_from_rows(rows)
        expected_ini = classic_txt.encode("utf-8")
        if csv_path.read_bytes() != expected_csv or ini_path.read_bytes() != expected_ini:
            raise ValueError(
                f"Tier 2 hash-pinned catalog drift in {csv_path.relative_to(root).as_posix()}"
            )

    return {
        "production_pairs": len(prod_csvs),
        "production_updated": prod_updated,
        "catalog_pairs": len(cat_csvs),
    }


def run_tier3_candidates(root: Path, *, check_only: bool) -> dict[str, Any]:
    """Build or verify the 14 trial candidate CSV+INI pairs via scripts/build_candidates.py."""
    if check_only:
        with TemporaryDirectory(prefix="dfg_cand_") as tmp:
            p1 = Path(tmp) / "p1"
            p2 = Path(tmp) / "p2"
            build_candidates.main(p1)
            build_candidates.main(p2)
            c1 = sorted(p1.glob("*.csv"))
            i1 = sorted(p1.glob("*.ini"))
            if len(c1) != 14 or len(i1) != 14:
                raise ValueError(f"Expected 14 candidate CSV/INI pairs, got {len(c1)}/{len(i1)}")
            for f in c1 + i1:
                if f.read_bytes() != (p2 / f.name).read_bytes():
                    raise ValueError(f"Non-deterministic candidate build: {f.name}")
            return {"candidate_csvs": len(c1), "candidate_inis": len(i1), "mode": "verified_temp"}

    out_dir = root / "generated_definitions" / "candidates"
    build_candidates.main(out_dir)
    csvs = sorted(out_dir.glob("*.csv"))
    inis = sorted(out_dir.glob("*.ini"))
    return {"candidate_csvs": len(csvs), "candidate_inis": len(inis), "mode": "regenerated"}


def run_tier4_paired_profiles(root: Path) -> dict[str, Any]:
    """Validate and double-pass render every Stage-2 reviewed paired profile in profiles/*.json."""
    profiles_dir = root / "profiles"
    if not profiles_dir.is_dir():
        return {"profiles_verified": 0}
    verified: list[str] = []
    for profile_path in sorted(profiles_dir.glob("*.json")):
        raw = profile_path.read_bytes()
        digest = hashlib.sha256(raw).hexdigest()
        doc = load_profile(profile_path, root, digest)
        points = plan_points(doc["points"])
        pm1, ini1 = render_pair(doc["manufacturer"], doc["model"], doc["category"], points)
        pm2, ini2 = render_pair(doc["manufacturer"], doc["model"], doc["category"], points)
        if pm1 != pm2 or ini1 != ini2:
            raise ValueError(f"Non-deterministic paired profile render: {profile_path.name}")
        verified.append(profile_path.name)
    return {"profiles_verified": len(verified), "profiles": verified}


def regenerate_all_tiers(root: Path, *, check_only: bool = False) -> dict[str, Any]:
    """Run all 4 regeneration tiers and return a structured summary."""
    t1 = run_tier1_vendor_engines(root, check_only=check_only)
    t2 = run_tier2_catalog_reserialization(root, check_only=check_only)
    t3 = run_tier3_candidates(root, check_only=check_only)
    t4 = run_tier4_paired_profiles(root)
    return {
        "mode": "check" if check_only else "regenerate",
        "tier1_vendor_engines": t1,
        "tier2_catalog_reserialization": t2,
        "tier3_candidates": t3,
        "tier4_paired_profiles": t4,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Regenerate or verify all 4 definition tiers deterministically."
    )
    parser.add_argument(
        "--check", action="store_true", help="Verify byte-for-byte parity without modifying files."
    )
    parser.add_argument("--json", action="store_true", help="Emit machine-readable JSON summary.")
    args = parser.parse_args(argv)

    summary = regenerate_all_tiers(ROOT, check_only=args.check)
    if args.json:
        print(json.dumps(summary, indent=2, ensure_ascii=False))
    else:
        t1 = summary["tier1_vendor_engines"]
        t2 = summary["tier2_catalog_reserialization"]
        t3 = summary["tier3_candidates"]
        t4 = summary["tier4_paired_profiles"]
        print(
            f"[REGEN-ALL-4TIER] mode={summary['mode']} | "
            f"tier1_prod_checked={t1['checked_in_production']} (updated={t1['updated']}) | "
            f"tier2_prod={t2['production_pairs']} (updated={t2['production_updated']}) "
            f"tier2_cat={t2['catalog_pairs']} | "
            f"tier3_candidates={t3['candidate_csvs']} CSV/{t3['candidate_inis']} INI | "
            f"tier4_paired_profiles={t4['profiles_verified']}"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
