"""
Universal File Versioning Engine for WebdynSunPM (.csv) and WebdynSun (.ini) definitions.

Maintains a deterministic, idempotent `VERSIONS.json` manifest inside every
`<Manufacturer>/<Range>/` directory across all catalog roots, tracking:
- Per-target (`WebdynSunPM` and `WebdynSun`) semantic versions (`MAJOR.MINOR.PATCH`)
- SHA-256 checksums, byte sizes, and register/variable counts
- Source document provenance (`sources/` files and hashes)
- Bounded revision history (auto-bumping PATCH on content hash change, no-op when unchanged)
"""

from __future__ import annotations

import hashlib
import json
import os
import tempfile
from datetime import UTC, datetime
from pathlib import Path
from typing import Any
from urllib.parse import quote

from DefFileGenerator.io_utils import staged_text_output

MAX_HISTORY_ENTRIES = 50


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _count_csv_registers(csv_path: Path) -> int:
    try:
        lines = [
            ln
            for ln in csv_path.read_text(encoding="utf-8-sig", errors="replace").splitlines()
            if ln.strip()
        ]
        return max(0, len(lines) - 1)
    except OSError:
        return 0


def _count_ini_variables(ini_path: Path) -> int:
    try:
        in_vars = False
        count = 0
        for raw in ini_path.read_text(encoding="utf-8", errors="replace").splitlines():
            s = raw.strip()
            if s.startswith("Modbus_VariablesTables={"):
                in_vars = True
                continue
            if in_vars:
                if s == "}":
                    break
                if s and not s.startswith("#") and ";" in s:
                    count += 1
        return count
    except OSError:
        return 0


def _bump_patch(version: str) -> str:
    parts = version.strip().lstrip("v").split(".")
    if len(parts) == 3 and all(p.isdigit() for p in parts):
        return f"{parts[0]}.{parts[1]}.{int(parts[2]) + 1}"
    return "1.0.1"


def _atomic_write_json(target: Path, payload: dict[str, Any]) -> None:
    target.parent.mkdir(parents=True, exist_ok=True)
    data = json.dumps(payload, indent=2, ensure_ascii=False) + "\n"
    fd, tmp_name = tempfile.mkstemp(prefix=".versions_", suffix=".tmp", dir=str(target.parent))
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_path, target)
    except Exception:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)
        raise


def update_range_versions(
    range_dir: Path,
    *,
    category: str | None = None,
    archived_sources: list[dict[str, Any]] | None = None,
    file_sources: dict[str, list[str]] | None = None,
) -> dict[str, Any]:
    """
    Updates `<range_dir>/VERSIONS.json` idempotently for all WebdynSunPM (.csv) and
    WebdynSun (.ini) files in a `<Manufacturer>/<Range>` directory.

    Returns the resulting version manifest dictionary.
    """
    mfg = range_dir.parent.name
    rng = range_dir.name
    versions_path = range_dir / "VERSIONS.json"
    if not range_dir.is_dir():
        return {
            "schema_version": "1.0",
            "manufacturer": mfg,
            "range": rng,
            "updated_at": datetime.now(UTC).replace(microsecond=0).isoformat(),
            "sources": [],
            "files": {},
        }

    existing: dict[str, Any] = {}
    if versions_path.is_file():
        try:
            loaded = json.loads(versions_path.read_text(encoding="utf-8-sig"))
            if isinstance(loaded, dict):
                existing = loaded
        except (OSError, json.JSONDecodeError):
            existing = {}

    if category is None and (
        existing.get("category") == range_dir.parent.name
        or range_dir.parent.parent.parent.name.lower() == "production"
    ):
        category = range_dir.parent.name
    if category is not None:
        mfg = range_dir.parent.parent.name

    existing_files: dict[str, dict[str, Any]] = existing.get("files", {})
    if not isinstance(existing_files, dict):
        existing_files = {}

    sources_dir = range_dir / "sources"
    source_entries: list[dict[str, Any]] = []
    has_local_sources = sources_dir.is_dir()
    if archived_sources is not None:
        source_entries = archived_sources
    elif has_local_sources:
        for sf in sorted(sources_dir.iterdir()):
            if sf.is_file() and sf.name not in ("README.md", "NOTES.md"):
                source_entries.append(
                    {
                        "filename": sf.name,
                        "size_bytes": sf.stat().st_size,
                        "sha256": _sha256_file(sf),
                    }
                )
    else:
        prior_sources = existing.get("sources")
        if isinstance(prior_sources, list):
            source_entries = [dict(s) for s in prior_sources if isinstance(s, dict)]
    source_names = [
        str(s["filename"]) for s in source_entries if isinstance(s.get("filename"), str)
    ]

    now_iso = datetime.now(UTC).replace(microsecond=0).isoformat()
    new_files: dict[str, dict[str, Any]] = {}
    identity_changed = (
        existing.get("manufacturer") != mfg
        or existing.get("category") != category
        or existing.get("range") != rng
    )
    changed = False

    targets: list[tuple[str, Path]] = []
    wpm_dir = range_dir / "WebdynSunPM"
    wsun_dir = range_dir / "WebdynSun"
    if wpm_dir.is_dir():
        for csv_f in sorted(wpm_dir.glob("*.csv")):
            targets.append(("WebdynSunPM", csv_f))
    if wsun_dir.is_dir():
        for ini_f in sorted(wsun_dir.glob("*.ini")):
            targets.append(("WebdynSun", ini_f))

    for target_name, fpath in targets:
        rel_key = f"{target_name}/{fpath.name}"
        file_sha = _sha256_file(fpath)
        file_size = fpath.stat().st_size
        reg_count = (
            _count_csv_registers(fpath)
            if target_name == "WebdynSunPM"
            else _count_ini_variables(fpath)
        )

        if "_S4E" in fpath.stem and any("_S4E" in s for s in source_names):
            linked_sources = [s for s in source_names if "_S4E" in s]
        elif any("_S4E" not in s for s in source_names):
            linked_sources = [s for s in source_names if "_S4E" not in s]
        else:
            linked_sources = list(source_names)

        prev = existing_files.get(rel_key)
        if file_sources is not None and rel_key in file_sources:
            file_linked_sources = file_sources[rel_key]
        elif (
            not has_local_sources
            and isinstance(prev, dict)
            and isinstance(prev.get("sources"), list)
        ):
            file_linked_sources = [str(s) for s in prev["sources"]]
        else:
            file_linked_sources = linked_sources
        if isinstance(prev, dict) and prev.get("sha256") == file_sha:
            # Strict idempotency: preserve existing version and history when content is unchanged
            if (
                prev.get("sources") != file_linked_sources
                or prev.get("size_bytes") != file_size
                or prev.get("register_count") != reg_count
            ):
                changed = True
            entry = dict(prev)
            entry["size_bytes"] = file_size
            entry["register_count"] = reg_count
            entry["sources"] = file_linked_sources
        else:
            changed = True
            if isinstance(prev, dict) and isinstance(prev.get("version"), str):
                new_ver = _bump_patch(prev["version"])
                raw_hist = prev.get("history")
                history = list(raw_hist) if isinstance(raw_hist, list) else []
            else:
                new_ver = "1.0.0"
                history = []
            history.append(
                {
                    "version": new_ver,
                    "sha256": file_sha,
                    "size_bytes": file_size,
                    "register_count": reg_count,
                    "updated_at": now_iso,
                    "sources": file_linked_sources,
                }
            )
            history = history[-MAX_HISTORY_ENTRIES:]
            entry = {
                "file": rel_key,
                "target": target_name,
                "version": new_ver,
                "sha256": file_sha,
                "size_bytes": file_size,
                "register_count": reg_count,
                "updated_at": now_iso,
                "sources": file_linked_sources,
                "history": history,
            }
        new_files[rel_key] = entry

    if set(existing_files.keys()) != set(new_files.keys()):
        changed = True
    if (has_local_sources or archived_sources is not None) and existing.get(
        "sources"
    ) != source_entries:
        changed = True

    manifest: dict[str, Any] = {
        "schema_version": "1.0",
        "manufacturer": mfg,
        **({"category": category} if category is not None else {}),
        "range": rng,
        "updated_at": now_iso if changed else existing.get("updated_at", now_iso),
        "sources": source_entries,
        "files": new_files,
    }

    if changed or identity_changed or not versions_path.is_file():
        _atomic_write_json(versions_path, manifest)

    return manifest


def write_range_sources_readme(
    range_dir: Path,
    manifest: dict[str, Any] | None = None,
) -> Path:
    """Writes/updates `<range_dir>/sources/README.md` with Source-to-Definition and File Versioning tables."""
    rng = range_dir.name
    sources_dir = range_dir / "sources"
    wpm_dir = range_dir / "WebdynSunPM"
    wsun_dir = range_dir / "WebdynSun"

    if manifest is None:
        manifest = update_range_versions(range_dir)
    mfg = str(manifest["manufacturer"])

    csv_sorted = sorted(wpm_dir.glob("*.csv")) if wpm_dir.is_dir() else []
    ini_sorted = sorted(wsun_dir.glob("*.ini")) if wsun_dir.is_dir() else []
    copied_sources = (
        sorted(
            f
            for f in sources_dir.iterdir()
            if f.is_file() and f.name not in ("README.md", "NOTES.md")
        )
        if sources_dir.is_dir()
        else []
    )
    csv_links = ", ".join(f"`WebdynSunPM/{f.name}`" for f in csv_sorted) or "_None_"
    ini_links = ", ".join(f"`WebdynSun/{f.name}`" for f in ini_sorted) or "_None_"
    version_files: dict[str, Any] = manifest.get("files", {})

    lines = [
        f"# {mfg} - {rng} Sources",
        "",
        f"Source documentation and traceability manifest for **{mfg} / {rng}**.",
        "",
        "## Source-to-Definition Mapping",
        "",
        "| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |",
        "|---|---:|---|---|---|",
    ]
    if copied_sources:
        s4e_csvs = [f for f in csv_sorted if "_S4E" in f.stem]
        s4e_inis = [f for f in ini_sorted if "_S4E" in f.stem]
        gen_csvs = [f for f in csv_sorted if "_S4E" not in f.stem]
        gen_inis = [f for f in ini_sorted if "_S4E" not in f.stem]
        for sf in copied_sources:
            if "_S4E" in sf.stem and s4e_csvs:
                row_csv = ", ".join(f"`WebdynSunPM/{f.name}`" for f in s4e_csvs)
                row_ini = ", ".join(f"`WebdynSun/{f.name}`" for f in s4e_inis) or "_None_"
            elif gen_csvs:
                row_csv = ", ".join(f"`WebdynSunPM/{f.name}`" for f in gen_csvs)
                row_ini = ", ".join(f"`WebdynSun/{f.name}`" for f in gen_inis) or "_None_"
            else:
                row_csv = csv_links
                row_ini = ini_links
            lines.append(
                f"| `{sf.name}` | {sf.stat().st_size} | `{_sha256_file(sf)}` | {row_csv} | {row_ini} |"
            )
    else:
        lines.append(
            f"| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | {csv_links} | {ini_links} |"
        )

    lines.extend(
        [
            "",
            "## File Versioning (`VERSIONS.json`)",
            "",
            "| File | Target | Version | Registers / Vars | SHA-256 |",
            "|---|---|---|---:|---|",
        ]
    )
    for rel_key in sorted(version_files.keys()):
        meta = version_files[rel_key]
        lines.append(
            f"| `{rel_key}` | `{meta.get('target', '')}` | `v{meta.get('version', '1.0.0')}` | {meta.get('register_count', 0)} | `{str(meta.get('sha256', ''))[:16]}` |"
        )

    lines.extend(
        [
            "",
            "## Generated Definition Files",
            "",
            "- **WebdynSunPM (`.csv`)**: " + csv_links,
            "- **WebdynSun (`.ini`)**: " + ini_links,
            "",
            "## Source Documents",
            "",
        ]
    )
    if copied_sources:
        lines.append("| File | Size (bytes) | SHA-256 |")
        lines.append("|---|---:|---|")
        for sf in copied_sources:
            lines.append(f"| `{sf.name}` | {sf.stat().st_size} | `{_sha256_file(sf)}` |")
    else:
        lines.extend(
            [
                "Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.",
                "No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.",
            ]
        )

    notes_path = sources_dir / "NOTES.md"
    if notes_path.is_file():
        notes_text = notes_path.read_text(encoding="utf-8", errors="replace").strip()
        if notes_text:
            lines.extend(["", notes_text])

    sources_dir.mkdir(parents=True, exist_ok=True)
    readme_path = sources_dir / "README.md"
    new_content = "\n".join(lines) + "\n"
    if not readme_path.is_file() or readme_path.read_text(encoding="utf-8") != new_content:
        with staged_text_output(str(readme_path), encoding="utf-8") as fp:
            fp.write(new_content)
    return readme_path


def sync_versioning_for_range(range_dir: Path, *, update_readme: bool = False) -> dict[str, Any]:
    """Updates `<range_dir>/VERSIONS.json` and optionally `<range_dir>/sources/README.md`."""
    manifest = update_range_versions(range_dir)
    if update_readme:
        write_range_sources_readme(range_dir, manifest)
    return manifest


def sync_versioning_for_output(output_path: Path | str) -> dict[str, Any] | None:
    """
    Dynamically updates versioning when a `.csv` or `.ini` file is written inside
    `<Manufacturer>/<Range>/WebdynSunPM/` or `<Manufacturer>/<Range>/WebdynSun/`.
    """
    p = Path(output_path).resolve()
    if p.parent.name not in ("WebdynSunPM", "WebdynSun"):
        return None
    range_dir = p.parent.parent
    if not range_dir.parent.exists():
        return None
    return sync_versioning_for_range(range_dir, update_readme=False)


def generate_catalog_readme(
    root_dir: Path,
    *,
    title: str | None = None,
    description: str | None = None,
) -> Path:
    """
    Generates a standardized, exact catalog-level `README.md` summarizing every
    `<Manufacturer>/<Range>/` directory, WebdynSunPM/WebdynSun counts, prefix
    breakdown, and manufacturer inventory.
    """
    import csv as _csv
    from collections import defaultdict

    catalog_title = title or f"Webdyn Catalog (`{root_dir.name}/`)"
    csv_files: list[Path] = []
    ini_files: list[Path] = []
    for dirpath, dirnames, filenames in os.walk(root_dir):
        dirnames[:] = sorted(d for d in dirnames if d != "sources")
        cur = Path(dirpath)
        if cur.name == "WebdynSunPM":
            for fn in sorted(filenames):
                if fn.lower().endswith(".csv"):
                    csv_files.append(cur / fn)
        elif cur.name == "WebdynSun":
            for fn in sorted(filenames):
                if fn.lower().endswith(".ini"):
                    ini_files.append(cur / fn)
    csv_files.sort()
    ini_files.sort()
    structure = (
        "<Manufacturer>/<Category>/<Range>"
        if any(len(path.relative_to(root_dir).parts) == 5 for path in csv_files)
        else "<Manufacturer>/<Range>"
    )
    catalog_desc = description or (
        f"Organized by `{structure}/` with `WebdynSunPM/` (`.csv`), "
        "`WebdynSun/` (`.ini`), and `VERSIONS.json` (deduplicated vendor source documents live in `sources/`)."
    )

    prefix_stats: dict[str, list[int]] = defaultdict(lambda: [0, 0, 0])  # files, regs, tags
    mfg_stats: dict[str, dict[str, Any]] = {}

    for csv_p in csv_files:
        rel_parts = csv_p.relative_to(root_dir).parts
        mfg = rel_parts[0] if len(rel_parts) >= 4 else csv_p.parent.parent.parent.name
        rng = rel_parts[1:-2]
        pfx = csv_p.name.split("_", 1)[0].upper()
        if pfx not in {"INV", "MET", "BAT", "SEN", "COM", "OTH"}:
            pfx = "OTH"

        reg_cnt = 0
        tag_cnt = 0
        try:
            with open(csv_p, encoding="utf-8-sig", errors="replace", newline="") as fp:
                rows = list(_csv.reader(fp, delimiter=";"))[1:]
                reg_cnt = len(rows)
                tag_cnt = sum(1 for r in rows if len(r) > 6 and r[6].strip())
        except OSError:
            pass

        prefix_stats[pfx][0] += 1
        prefix_stats[pfx][1] += reg_cnt
        prefix_stats[pfx][2] += tag_cnt

        ms = mfg_stats.setdefault(
            mfg, {"ranges": set(), "csvs": 0, "inis": 0, "regs": 0, "tags": 0}
        )
        ms["ranges"].add(rng)
        ms["csvs"] += 1
        ms["regs"] += reg_cnt
        ms["tags"] += tag_cnt

    for ini_p in ini_files:
        rel_parts = ini_p.relative_to(root_dir).parts
        mfg = rel_parts[0] if len(rel_parts) >= 4 else ini_p.parent.parent.parent.name
        ms = mfg_stats.setdefault(
            mfg, {"ranges": set(), "csvs": 0, "inis": 0, "regs": 0, "tags": 0}
        )
        ms["inis"] += 1

    cat_labels = {
        "INV": "Inverter",
        "MET": "Meter",
        "BAT": "Battery",
        "SEN": "Sensor",
        "COM": "Logger / Gateway",
        "OTH": "Other / IO",
    }

    lines = [
        f"# {catalog_title}",
        "",
        catalog_desc,
        "",
        f"Contains **{len(csv_files)} definition files** (`WebdynSunPM/*.csv`), **{len(ini_files)} `.ini` companions** (`WebdynSun/*.ini`), across **{len(mfg_stats)} manufacturers**.",
        "",
        "## Prefix Breakdown",
        "",
        "| Prefix | Category | Files | Registers | Active Tags |",
        "|---|---|---:|---:|---:|",
    ]
    for pfx in ("BAT", "COM", "INV", "MET", "OTH", "SEN"):
        f_cnt, r_cnt, t_cnt = prefix_stats[pfx]
        lines.append(f"| `{pfx}_` | {cat_labels[pfx]} | {f_cnt} | {r_cnt:,} | {t_cnt:,} |")

    lines.extend(
        [
            "",
            "## Manufacturers Inventory",
            "",
            "| Manufacturer | Ranges | WebdynSunPM (`.csv`) | WebdynSun (`.ini`) | Registers | Active Tags |",
            "|---|---:|---:|---:|---:|---:|",
        ]
    )
    for mfg in sorted(mfg_stats.keys()):
        ms = mfg_stats[mfg]
        link = f"./{quote(mfg)}/"
        if (root_dir / mfg / "README.md").is_file():
            link += "README.md"
        lines.append(
            f"| [`{mfg}`]({link}) | {len(ms['ranges'])} | {ms['csvs']} | {ms['inis']} | {ms['regs']:,} | {ms['tags']:,} |"
        )

    readme_path = root_dir / "README.md"
    content = "\n".join(lines) + "\n"
    if (
        not readme_path.is_file()
        or readme_path.read_text(encoding="utf-8", errors="replace") != content
    ):
        with staged_text_output(str(readme_path), encoding="utf-8") as fp:
            fp.write(content)
    return readme_path
