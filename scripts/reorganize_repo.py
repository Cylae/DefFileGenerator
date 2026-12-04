#!/usr/bin/env python3
"""
Repository-Wide Architecture Organizer, Consolidator & Dual-Target Builder.

Enforces the canonical Webdyn catalog schema universally across every root directory:
    <root>/<Manufacturer>/<Range>/
        WebdynSunPM/<PREFIX>_<Manufacturer>_<Range>_Generic.csv
        WebdynSun/<PREFIX>_<Manufacturer>_<Range>_Generic.ini
        sources/<matched_manufacturer_manuals + README.md>
"""

from __future__ import annotations

import os
import re
import shutil
import stat
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from DefFileGenerator.foxess_definitions_engine import (  # noqa: E402
    UPSTREAM_RANGE_SPECS,
    generate_all_foxess_ranges,
)
from DefFileGenerator.range_consolidator import (  # noqa: E402
    canonical_manufacturer,
    consolidate_directory,
    is_legacy_range,
)
from DefFileGenerator.versioning import (  # noqa: E402
    generate_catalog_readme,
    sync_versioning_for_range,
)

LOCAL_SOURCES_ROOT = REPO_ROOT / "sources"
FOXESS_LOCAL_MANUALS = LOCAL_SOURCES_ROOT / "manuals" / "FoxESS"
SMA_LOCAL_MANUALS = LOCAL_SOURCES_ROOT / "manuals" / "SMA"
SHARE_ROOT = Path(r"\\WDN-FILES.WEBDYN.COM\Support\Equipementiers")
MAX_SOURCE_COPY_BYTES = 20 * 1024 * 1024  # 20 MiB cap per source manual copy
VALID_SOURCE_EXTS = frozenset(
    {".pdf", ".xlsx", ".xls", ".xlsm", ".xml", ".json", ".txt", ".csv", ".html", ".htm"}
)

CURATED_FOXESS_SOURCES: dict[str, list[Path]] = {
    "P3_H3_Pro": [
        FOXESS_LOCAL_MANUALS / "FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf",
        FOXESS_LOCAL_MANUALS / "FoxESS-P3-5.0-SH-P3-15.0-SH-Oswiadczenie.pdf",
        SHARE_ROOT / "Fox ESS" / "RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md",
    ],
    "G_MAX": [
        FOXESS_LOCAL_MANUALS / "G-MAX Communication Protocol modbusTcp-EN-20250425(1).xlsx",
    ],
    "R_Series": [
        FOXESS_LOCAL_MANUALS / "FoxESS RSeries xml file.xml",
        FOXESS_LOCAL_MANUALS / "FR-R-Series-Datasheet-4.20.pdf",
        FOXESS_LOCAL_MANUALS / "RSeries - Sunspec_Modbus_FOXESS_V1.06.pdf",
    ],
    "R_V_H3plus_GmaxPlus": [
        FOXESS_LOCAL_MANUALS / "RVH3plus- Sunspec_Modbus_FOXESS_V1.07(20250909).pdf",
        FOXESS_LOCAL_MANUALS / "R&V&H3plus&GmaxPlus-_Sunspec_Modbus_FOXESS_V1.08(20260514).pdf",
        FOXESS_LOCAL_MANUALS / "EN-V-VL-Series-User-Manual-V1.3.pdf",
    ],
    "Battery_HV_ECS_EP_Mira": [
        FOXESS_LOCAL_MANUALS / "FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf",
        FOXESS_LOCAL_MANUALS / "FoxESS_Modbus_Protocol_V1.05.04.00.pdf",
        FOXESS_LOCAL_MANUALS / "EN-Mini-Qube-datasheet-V1.1-20250523-2.pdf",
        FOXESS_LOCAL_MANUALS / "Fox_ESS_MQ2200_User_Manual.pdf",
    ],
}
for _rng_key, _meta in UPSTREAM_RANGE_SPECS.items():
    CURATED_FOXESS_SOURCES[_rng_key] = [FOXESS_LOCAL_MANUALS / s for s in _meta["sources"]]

CURATED_SMA_SOURCES: dict[str, list[Path]] = {
    "Sunny_Tripower_X": [
        SMA_LOCAL_MANUALS / "parameterlist_fr_V3_16_20_R.html",
        SMA_LOCAL_MANUALS / "WPM01DC8D_SMA_STPX_S4E.csv",
    ],
}

_GENERIC_SOURCE_TOKENS = frozenset(
    {
        "general",
        "generic",
        "modbus",
        "modbustcp",
        "modbusrtu",
        "protocol",
        "manual",
        "user",
        "guide",
        "series",
        "inverter",
        "inverters",
        "meter",
        "meters",
        "battery",
        "batteries",
        "sensor",
        "sensors",
        "other",
        "logger",
        "communication",
        "comm",
        "rtu",
        "tcp",
        "sunspec",
        "data",
        "table",
        "map",
        "regmap",
        "register",
        "registers",
        "power",
        "solar",
        "energy",
        "storage",
        "bess",
        "ems",
        "bms",
        "pcs",
        "cabinet",
        "cells",
        "controller",
        "local",
        "localcontroler",
        "localcontroller",
        "hybrid",
        "single",
        "phase",
        "three",
        "grid",
        "smart",
        "webdyn",
        "webdynsun",
        "webdynsunpm",
        "allinone",
        "pro",
        "plus",
        "mini",
        "max",
        "eco",
        "std",
        "standard",
        "all",
        "en",
        "fr",
        "de",
        "es",
        "it",
        "v1",
        "v2",
        "v3",
        "v4",
        "v5",
        "v6",
        "v7",
        "ver",
        "version",
        "rev",
        "sofar",
        "huawei",
        "fronius",
        "sma",
        "abb",
        "solaredge",
        "sungrow",
        "goodwe",
        "socomec",
        "schneider",
        "growatt",
        "foxess",
        "kaco",
        "solis",
        "deye",
        "dyness",
        "mars",
        "marsenergy",
        "marsrenewable",
        "chint",
        "x7",
    }
)


_LOCAL_CACHE_BY_MFG: dict[str, dict[str, Path]] = {}


def _index_local_sources() -> dict[str, list[Path]]:
    idx: dict[str, list[Path]] = {}
    if not LOCAL_SOURCES_ROOT.exists():
        return idx
    for p in sorted(LOCAL_SOURCES_ROOT.rglob("*")):
        if not p.is_file() or p.suffix.lower() not in VALID_SOURCE_EXTS:
            continue
        if p.name in {"MANIFEST.json", "README.md"}:
            continue
        rel = p.relative_to(LOCAL_SOURCES_ROOT)
        parts = rel.parts
        mfg_tok = parts[1] if len(parts) >= 2 and parts[0].lower() == "manuals" else parts[0]
        key = canonical_manufacturer(mfg_tok).lower()
        idx.setdefault(key, []).append(p)
    return idx


def _find_matching_sources(
    mfg: str,
    rng: str,
    csv_names: list[str],
    local_index: dict[str, list[Path]],
    share_checked: dict[str, list[Path]],
) -> list[Path]:
    if mfg == "FoxESS" and rng in CURATED_FOXESS_SOURCES:
        return [
            p
            for p in CURATED_FOXESS_SOURCES[rng]
            if p.is_file() and p.stat().st_size <= MAX_SOURCE_COPY_BYTES
        ]
    if mfg == "X7":
        x7 = (
            LOCAL_SOURCES_ROOT / "manuals" / "X7" / "X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx"
        )
        return [x7] if x7.is_file() else []
    if mfg == "MarsEnergy":
        mars = REPO_ROOT / "stress_test_data" / "MarsLocalController_IO List_ModbusTCP_V7.0.xlsx"
        return [mars] if mars.is_file() else []
    if mfg == "Dyness":
        dyn_dir = LOCAL_SOURCES_ROOT / "manuals" / "Dyness"
        if dyn_dir.is_dir():
            files = [f for f in sorted(dyn_dir.iterdir()) if f.is_file()]
            if files:
                return files

    raw_tokens = re.split(r"[_\-.]+", rng)
    for cname in csv_names:
        parts = Path(cname).stem.split("_", 2)
        if len(parts) == 3:
            raw_tokens.extend(re.split(r"[_\-.]+", parts[2]))
    specific_tokens = {
        t.lower()
        for t in raw_tokens
        if len(t) >= 3
        and not t.isdigit()
        and t.lower() not in _GENERIC_SOURCE_TOKENS
        and t.lower() != mfg.lower()
    }

    def _doc_matches(doc_path: Path) -> bool:
        if not specific_tokens:
            return False
        doc_name = doc_path.name.lower()
        doc_text = re.sub(r"[^a-z0-9]+", " ", doc_name)
        doc_compact = re.sub(r"[^a-z0-9]+", "", doc_name)
        for tok in specific_tokens:
            tok_compact = re.sub(r"[^a-z0-9]+", "", tok)
            if len(tok_compact) < 3:
                continue
            if re.search(rf"(?:^| ){re.escape(tok)}(?: |$)", doc_text) or (
                len(tok_compact) >= 5 and tok_compact in doc_compact
            ):
                return True
        return False

    matches: list[Path] = []
    if mfg == "SMA" and rng in CURATED_SMA_SOURCES:
        matches.extend(
            p
            for p in CURATED_SMA_SOURCES[rng]
            if p.is_file() and p.stat().st_size <= MAX_SOURCE_COPY_BYTES
        )
    for cf in local_index.get(mfg.lower(), []):
        if _doc_matches(cf):
            matches.append(cf)

    mfg_key = mfg.lower()
    if mfg_key not in share_checked:
        found: list[Path] = []
        # Fast path: index already-downloaded sources in production/ to avoid slow repeated SMB walks
        prod_mfg_dir = REPO_ROOT / "production" / mfg
        if prod_mfg_dir.is_dir():
            for f in sorted(prod_mfg_dir.rglob("*")):
                if (
                    f.is_file()
                    and "sources" in f.parts
                    and f.name != "README.md"
                    and f.suffix.lower() in VALID_SOURCE_EXTS
                    and f.stat().st_size <= MAX_SOURCE_COPY_BYTES
                ):
                    found.append(f)
        if not found and SHARE_ROOT.exists():
            for d in SHARE_ROOT.iterdir():
                if d.is_dir() and canonical_manufacturer(d.name).lower() == mfg_key:
                    for f in sorted(d.rglob("*")):
                        if (
                            f.is_file()
                            and f.suffix.lower() in VALID_SOURCE_EXTS
                            and f.name.lower() != "thumbs.db"
                            and f.stat().st_size <= MAX_SOURCE_COPY_BYTES
                            and ("sources" in str(f).lower() or "manual" in str(f).lower())
                        ):
                            found.append(f)
                    break
        share_checked[mfg_key] = found

    for sf in share_checked[mfg_key]:
        if _doc_matches(sf):
            matches.append(sf)

    dedup: dict[str, Path] = {}
    for m in matches:
        if m.name not in dedup and m.is_file() and m.stat().st_size <= MAX_SOURCE_COPY_BYTES:
            dedup[m.name] = m
    return list(dedup.values())


def populate_sources_for_root(
    root_dir: Path,
    local_index: dict[str, list[Path]],
    share_checked: dict[str, list[Path]],
    *,
    copy_binary_sources: bool = True,
) -> int:
    """Populate <Manufacturer>/<Range>/sources/ across every consolidated range."""
    copied_total = 0
    if not root_dir.exists():
        return 0

    for mfg_dir in sorted(d for d in root_dir.iterdir() if d.is_dir()):
        mfg = mfg_dir.name
        for rng_dir in sorted(d for d in mfg_dir.iterdir() if d.is_dir()):
            rng = rng_dir.name
            wpm_dir = rng_dir / "WebdynSunPM"
            sources_dir = rng_dir / "sources"
            if not wpm_dir.is_dir():
                continue

            csv_list = sorted(wpm_dir.glob("*.csv"))

            sources_dir.mkdir(parents=True, exist_ok=True)
            if copy_binary_sources and not is_legacy_range(rng_dir):
                desired = _find_matching_sources(
                    mfg, rng, [c.name for c in csv_list], local_index, share_checked
                )
                desired_names = {d.name for d in desired}
                for old_f in list(sources_dir.iterdir()):
                    if (
                        old_f.is_file()
                        and old_f.name not in {"README.md", "NOTES.md"}
                        and old_f.name not in desired_names
                    ):
                        os.chmod(old_f, stat.S_IWRITE)
                        old_f.unlink()
                for src_doc in desired:
                    dst_doc = sources_dir / src_doc.name
                    if dst_doc.resolve() == src_doc.resolve():
                        continue
                    src_size = src_doc.stat().st_size
                    if dst_doc.exists() and dst_doc.stat().st_size == src_size:
                        continue
                    shutil.copyfile(str(src_doc), str(dst_doc))
                    copied_total += 1
            sync_versioning_for_range(rng_dir, update_readme=True)

    return copied_total


def main() -> int:
    local_index = _index_local_sources()
    share_checked: dict[str, list[Path]] = {}

    fox_targets = [
        REPO_ROOT / "production",
        REPO_ROOT / "Definitions",
        REPO_ROOT / "generated_definitions",
        REPO_ROOT / "tagged_definitions",
        REPO_ROOT / "FoxESS_P3_H3_Pro_Definitions",
    ]
    print(
        "Generating complete FoxESS ranges (inverters, batteries, meters, sensors)...", flush=True
    )
    fox_res = generate_all_foxess_ranges(fox_targets)
    print(f"  -> Emitted {len(fox_res)} FoxESS Generic ranges", flush=True)

    # Clean legacy stray dirs inside FoxESS_P3_H3_Pro_Definitions and stray flat files in Definitions/
    fox_bundle = REPO_ROOT / "FoxESS_P3_H3_Pro_Definitions"
    for stray in (
        "P3_Pro",
        "H3_Pro",
        "Commun",
        "Autres_Gammes_FoxESS",
        "GMAX",
        "H3",
        "P3",
        "R",
        "SUNSPEC",
    ):
        p = fox_bundle / stray
        if p.is_dir():
            shutil.rmtree(p, ignore_errors=True)
    # Remove any non-WebdynSunPM flat CSVs left in Definitions/ by legacy scripts
    defs_root = REPO_ROOT / "Definitions"
    for flat_csv in list(defs_root.glob("*.csv")) + list(
        (defs_root / "Solis").glob("*.csv") if (defs_root / "Solis").is_dir() else []
    ):
        flat_csv.unlink(missing_ok=True)
    if (defs_root / "Solis").is_dir() and not any((defs_root / "Solis").iterdir()):
        (defs_root / "Solis").rmdir()
    # Ensure BESS ranges X7_BESS and G_MAX carry canonical BAT_ prefix (without deleting data)
    for rname in (
        "production",
        "Definitions",
        "generated_definitions",
        "tagged_definitions",
        "FoxESS_P3_H3_Pro_Definitions",
        "X7_Definitions",
    ):
        for old_p, new_name, cat_fix in [
            (
                REPO_ROOT
                / rname
                / "FoxESS"
                / "G_MAX"
                / "WebdynSunPM"
                / "INV_FoxESS_G_MAX_Generic.csv",
                "BAT_FoxESS_G_MAX_Generic.csv",
                "Battery",
            ),
            (
                REPO_ROOT / rname / "X7" / "X7_BESS" / "WebdynSunPM" / "INV_X7_X7_BESS_Generic.csv",
                "BAT_X7_X7_BESS_Generic.csv",
                "Battery",
            ),
        ]:
            if old_p.is_file():
                dst_p = old_p.parent / new_name
                raw_txt = old_p.read_text(encoding="utf-8", errors="replace")
                lines = raw_txt.splitlines()
                if lines and ";" in lines[0]:
                    cols = lines[0].split(";")
                    if len(cols) > 1:
                        cols[1] = cat_fix
                        lines[0] = ";".join(cols)
                dst_p.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-8"))
                old_p.unlink()

    all_roots = [
        REPO_ROOT / "production",
        REPO_ROOT / "Definitions",
        REPO_ROOT / "generated_definitions",
        REPO_ROOT / "tagged_definitions",
        REPO_ROOT / "FoxESS_P3_H3_Pro_Definitions",
        REPO_ROOT / "Dyness_DH_Series_Definitions",
        REPO_ROOT / "MarsRenewable_Definitions",
        REPO_ROOT / "X7_Definitions",
    ]
    for root_dir in all_roots:
        if not root_dir.exists():
            continue
        print(f"Consolidating & structuring {root_dir.name}/ ...", flush=True)
        st = consolidate_directory(root_dir, generate_ini=True, dedup_cross_range=True)
        src_copied = populate_sources_for_root(
            root_dir, local_index, share_checked, copy_binary_sources=True
        )
        print(f"  -> {st} | sources_copied={src_copied}", flush=True)

    # Synchronize FoxESS_P3_H3_Pro_Definitions P3_H3_Pro/P3_Pro/H3_Pro/G_MAX/R_Series/R_V_H3plus_GmaxPlus from production/FoxESS
    prod_fox = REPO_ROOT / "production" / "FoxESS"
    if fox_bundle.is_dir() and prod_fox.is_dir():
        for rng_d in sorted(d for d in prod_fox.iterdir() if d.is_dir()):
            if is_legacy_range(rng_d):
                continue
            dst_r = fox_bundle / "FoxESS" / rng_d.name
            shutil.copytree(rng_d, dst_r, dirs_exist_ok=True)

    # Update standardized catalog READMEs (production, Definitions, generated_definitions, tagged_definitions)
    catalog_meta = {
        "production": (
            "Webdyn Production Definitions Library (`production/`)",
            "Official certified library of industrial equipment Modbus definitions organized by `<Manufacturer>/<Range>/` with `WebdynSunPM/`, `WebdynSun/`, `sources/`, and `VERSIONS.json`.",
        ),
        "Definitions": (
            "Webdyn Definitions Catalog (`Definitions/`)",
            "Validated core equipment definitions organized by `<Manufacturer>/<Range>/` with `WebdynSunPM/`, `WebdynSun/`, `sources/`, and `VERSIONS.json`.",
        ),
        "generated_definitions": (
            "Generated Definitions Staging Catalog (`generated_definitions/`)",
            "Raw & extracted definitions staging catalog organized by `<Manufacturer>/<Range>/` with `WebdynSunPM/`, `WebdynSun/`, `sources/`, and `VERSIONS.json`.",
        ),
        "tagged_definitions": (
            "Tagged Definitions Catalog (`tagged_definitions/`)",
            "Semantically tagged SunPM definitions catalog organized by `<Manufacturer>/<Range>/` with `WebdynSunPM/`, `WebdynSun/`, `sources/`, and `VERSIONS.json`.",
        ),
    }
    for cat_name, (cat_title, cat_desc) in catalog_meta.items():
        cat_dir = REPO_ROOT / cat_name
        if cat_dir.is_dir():
            generate_catalog_readme(cat_dir, title=cat_title, description=cat_desc)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
