#!/usr/bin/env python3
"""Generate a comprehensive README.md and CATALOG.json index for the production/ directory."""

from __future__ import annotations

import argparse
import csv
import io
import json
import sys
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

WORKSPACE_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(WORKSPACE_ROOT))

from DefFileGenerator.catalog_service import (  # noqa: E402
    CATEGORY_BY_PREFIX,
    _companion,
    _normalize_key,
    classify_source_provenance,
    load_sources_index_with_roles,
    resolve_legacy_range_alias,
)
from DefFileGenerator.core.compiler import compute_quality_scorecard  # noqa: E402
from DefFileGenerator.core.models import ValidationIssue, ValidationReport  # noqa: E402
from DefFileGenerator.def_gen import Generator  # noqa: E402
from DefFileGenerator.io_utils import iter_definition_csvs, staged_text_output  # noqa: E402
from DefFileGenerator.semantics.auditor import audit_csv_overlaps  # noqa: E402
from DefFileGenerator.versioning import generate_catalog_readme  # noqa: E402
from DefFileGenerator.webdynsun_ini import analyze_webdynsun_ini  # noqa: E402

_GRADES_ORDER = ("A+", "A", "B", "C", "D", "F")
_PROVENANCE_ORDER = (
    "verified_primary",
    "sunspec_pics",
    "datasheet_reference",
    "legacy_unlinked",
)


def _evaluate_directory_items(
    target_dir: Path,
    *,
    sources_by_def: dict[str, tuple[str, ...]],
    sources_by_mfg: dict[str, tuple[str, ...]],
    role_by_path: dict[str, str],
    generator: Generator,
) -> tuple[list[dict[str, Any]], dict[str, dict[str, Any]], dict[str, int], dict[str, int]]:
    """Evaluate all definition CSVs in *target_dir* with QualityScorecard and provenance."""
    csv_files = iter_definition_csvs(target_dir)
    prefixes: dict[str, int] = defaultdict(int)
    manufacturers: dict[str, int] = defaultdict(int)
    legacy_aliases: dict[str, dict[str, Any]] = {}
    items: list[dict[str, Any]] = []

    for csv_path in csv_files:
        rel_path = csv_path.relative_to(target_dir).as_posix()
        rel_parts = csv_path.relative_to(target_dir).parts
        prefix = csv_path.name.split("_", 1)[0]
        mfg = rel_parts[0] if len(rel_parts) >= 2 else "Unknown"
        model = rel_parts[1] if len(rel_parts) >= 3 else csv_path.stem
        category = CATEGORY_BY_PREFIX.get(prefix, "Other")

        raw_bytes = csv_path.read_bytes()
        csv_text = raw_bytes.decode("utf-8-sig", errors="replace")
        parsed_rows = [
            row
            for row in csv.reader(io.StringIO(csv_text, newline=""), delimiter=";")
            if row and any(cell.strip() for cell in row)
        ]
        if parsed_rows and len(parsed_rows[0]) > 1 and parsed_rows[0][1].strip():
            category = parsed_rows[0][1].strip()
        reg_count = max(0, len(parsed_rows) - 1)

        val_report = generator.validate_csv_detailed(
            str(csv_path),
            strict=True,
            strict_overlap=False,
            check_overlap=False,
        )
        overlap_issues = audit_csv_overlaps(parsed_rows, strict_overlap=False)
        genuine_overlaps = [iss for iss in overlap_issues if iss.code == "ADDRESS_OVERLAP"]
        bitfield_views = [iss for iss in overlap_issues if iss.code == "VALID_BITFIELD_VIEW"]
        merged_issues = [
            *val_report.issues,
            *[
                ValidationIssue(
                    line=iss.line,
                    severity=iss.severity,
                    code=iss.code,
                    field=iss.field,
                    message=iss.message,
                )
                for iss in genuine_overlaps
            ],
        ]
        merged_report = ValidationReport(
            is_valid=val_report.is_valid,
            register_count=val_report.register_count,
            issues=merged_issues,
            stats=val_report.stats,
        )

        ini_stats: dict[str, Any] | None = None
        indexed_source: str | None = None
        try:
            ini_path, indexed_source = _companion(csv_path)
            if ini_path.is_file():
                ini_stats = analyze_webdynsun_ini(
                    ini_path.read_text(encoding="utf-8", errors="replace")
                )
        except (OSError, ValueError):
            ini_stats = None

        scorecard = compute_quality_scorecard(csv_text, merged_report, ini_stats=ini_stats)

        src_docs = (
            sources_by_def.get(csv_path.name.casefold())
            or sources_by_mfg.get(_normalize_key(mfg))
            or ()
        )
        if indexed_source:
            prov_status = "verified_primary"
        else:
            prov_status = classify_source_provenance(src_docs, role_by_path)

        alias_info = resolve_legacy_range_alias(mfg, model, category)
        if alias_info is not None:
            legacy_aliases[alias_info["key"]] = alias_info

        prefixes[prefix] += 1
        manufacturers[mfg] += 1
        item: dict[str, Any] = {
            "filename": csv_path.name,
            "path": rel_path,
            "prefix": prefix,
            "manufacturer": mfg,
            "model": model,
            "registers": reg_count,
            "size_bytes": len(raw_bytes),
            "quality_scorecard": {
                "score": scorecard.score,
                "grade": scorecard.grade,
                "dimensions": scorecard.dimensions,
                "metrics": {
                    **scorecard.metrics,
                    "valid_bitfield_views": len(bitfield_views),
                },
            },
            "source_provenance_status": prov_status,
        }
        if alias_info is not None:
            item["display_label"] = alias_info["canonical_label"]
            item["legacy_alias"] = alias_info["key"]
        items.append(item)

    items.sort(
        key=lambda entry: (str(entry["manufacturer"]).lower(), str(entry["filename"]).lower())
    )
    sorted_aliases = {k: legacy_aliases[k] for k in sorted(legacy_aliases.keys(), key=str.lower)}
    return items, sorted_aliases, dict(sorted(prefixes.items())), dict(manufacturers)


def _summarize_items(items: list[dict[str, Any]]) -> dict[str, Any]:
    """Compute aggregate QualityScorecard & provenance statistics for a list of catalog items."""
    if not items:
        return {
            "total_files": 0,
            "average_score": 0.0,
            "min_score": 0,
            "max_score": 0,
            "grade_distribution": {g: 0 for g in _GRADES_ORDER},
            "provenance_distribution": {p: 0 for p in _PROVENANCE_ORDER},
            "genuine_overlaps_total": 0,
            "valid_bitfield_views_total": 0,
        }

    scores = [int(it["quality_scorecard"]["score"]) for it in items]
    grades = Counter(str(it["quality_scorecard"]["grade"]) for it in items)
    provs = Counter(str(it["source_provenance_status"]) for it in items)
    overlaps_total = sum(
        int(it["quality_scorecard"]["metrics"].get("overlap_count", 0)) for it in items
    )
    bf_views_total = sum(
        int(it["quality_scorecard"]["metrics"].get("valid_bitfield_views", 0)) for it in items
    )
    return {
        "total_files": len(items),
        "average_score": round(sum(scores) / len(scores), 2),
        "min_score": min(scores),
        "max_score": max(scores),
        "grade_distribution": {g: grades.get(g, 0) for g in _GRADES_ORDER},
        "provenance_distribution": {p: provs.get(p, 0) for p in _PROVENANCE_ORDER},
        "genuine_overlaps_total": overlaps_total,
        "valid_bitfield_views_total": bf_views_total,
    }


def write_production_machine_catalog(prod_dir: Path) -> Path:
    """Write deterministic production/CATALOG.json indexing certified WebdynSunPM definitions."""
    sources_dir = prod_dir.parent / "sources"
    sources_by_def, sources_by_mfg, role_by_path = load_sources_index_with_roles(
        sources_dir if sources_dir.is_dir() else None
    )
    generator = Generator()

    items, legacy_aliases, prefixes, manufacturers = _evaluate_directory_items(
        prod_dir,
        sources_by_def=sources_by_def,
        sources_by_mfg=sources_by_mfg,
        role_by_path=role_by_path,
        generator=generator,
    )

    catalog_dir = prod_dir.parent / "catalog"
    if catalog_dir.is_dir():
        catalog_items, _, _, _ = _evaluate_directory_items(
            catalog_dir,
            sources_by_def=sources_by_def,
            sources_by_mfg=sources_by_mfg,
            role_by_path=role_by_path,
            generator=generator,
        )
    else:
        catalog_items = []

    payload: dict[str, Any] = {
        "total_files": len(items),
        "prefixes": prefixes,
        "manufacturers_count": len(manufacturers),
        "manufacturers": dict(
            sorted(manufacturers.items(), key=lambda kv: (-kv[1], kv[0].lower()))
        ),
        "scorecard_summary": {
            "production": _summarize_items(items),
            "catalog": _summarize_items(catalog_items),
        },
        "legacy_range_aliases": legacy_aliases,
        "items": items,
        "definitions": items,
    }
    out_file = prod_dir / "CATALOG.json"
    with staged_text_output(out_file, encoding="utf-8") as handle:
        json.dump(payload, handle, indent=2, ensure_ascii=False)
        handle.write("\n")
    return out_file


_TRACEABILITY_MARKER = "## Source Documents & Vendor Traceability"


def _render_sources_traceability_section(sources_dir: Path) -> str | None:
    """Render the Source Documents & Vendor Traceability section from sources/MANIFEST.json."""
    manifest_path = sources_dir / "MANIFEST.json"
    if not manifest_path.is_file():
        return None
    try:
        payload = json.loads(manifest_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None
    documents = payload.get("documents") if isinstance(payload, dict) else None
    if not isinstance(documents, list) or not documents:
        return None

    by_mfg: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for doc in documents:
        if isinstance(doc, dict) and isinstance(doc.get("manufacturer"), str):
            by_mfg[doc["manufacturer"]].append(doc)
    if not by_mfg:
        return None

    lines = [
        _TRACEABILITY_MARKER,
        "",
        "Official manufacturer manuals, Modbus register tables, and SunSpec PICS workbooks are archived locally under [`sources/`](../sources/) and sealed by SHA-256 digests in [`sources/MANIFEST.json`](../sources/MANIFEST.json).",
        "",
        "- **Full traceability matrix**: [`production/SOURCES.md`](./SOURCES.md)",
        "- **Machine-readable production catalog**: [`production/CATALOG.json`](./CATALOG.json)",
        "- **Hardware wiring guide**: [`docs/wiring-guide.md`](../docs/wiring-guide.md)",
        "",
        "| Manufacturer | Categories | Indexed Sources | Linked Definitions |",
        "|---|---|:---:|:---:|",
    ]
    for mfg, docs in sorted(by_mfg.items()):
        cats = ", ".join(sorted({str(d.get("category") or "Protocol") for d in docs}))
        total_defs = sum(len(d.get("definitions_generated") or []) for d in docs)
        lines.append(f"| **{mfg}** | {cats} | `{len(docs)}` | `{total_defs}` |")
    return "\n".join(lines) + "\n"


def _attach_sources_traceability(
    readme_path: Path,
    sources_dir: Path,
    prior_section: str | None = None,
) -> None:
    """Attach or preserve the Source Documents & Vendor Traceability section in production/README.md."""
    section = _render_sources_traceability_section(sources_dir) or prior_section
    if not section or not readme_path.is_file():
        return
    current = readme_path.read_text(encoding="utf-8", errors="replace")
    if _TRACEABILITY_MARKER in current:
        before, after = current.split(_TRACEABILITY_MARKER, 1)
        next_idx = after.find("\n## ")
        updated = before + section + (after[next_idx:] if next_idx != -1 else "")
    else:
        updated = current.rstrip() + "\n\n" + section
    if updated != current:
        with staged_text_output(readme_path, encoding="utf-8") as handle:
            handle.write(updated)


def generate_catalog(
    prod_dir: Path | None = None,
    sources_dir: Path | None = None,
) -> tuple[Path, Path]:
    target_prod = prod_dir if prod_dir is not None else WORKSPACE_ROOT / "production"
    target_sources = sources_dir if sources_dir is not None else target_prod.parent / "sources"
    readme_path = target_prod / "README.md"
    prior_section: str | None = None
    if readme_path.is_file():
        prior_text = readme_path.read_text(encoding="utf-8", errors="replace")
        if _TRACEABILITY_MARKER in prior_text:
            after = prior_text.split(_TRACEABILITY_MARKER, 1)[1]
            next_idx = after.find("\n## ")
            prior_section = _TRACEABILITY_MARKER + (after[:next_idx] if next_idx != -1 else after)

    json_out = write_production_machine_catalog(target_prod)
    readme_out = generate_catalog_readme(
        target_prod, title="Webdyn Production Definitions Library (`production/`)"
    )
    _attach_sources_traceability(readme_out, target_sources, prior_section=prior_section)
    print(f"Catalog successfully written to {readme_out} and {json_out}")
    return readme_out, json_out


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--production", action="store_true", help="Refresh production/CATALOG.json and README.md."
    )
    args = parser.parse_args()
    generate_catalog()
