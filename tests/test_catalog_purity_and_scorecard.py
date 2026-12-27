"""Phase 4 regression tests for overlap purity, QualityScorecard, provenance, and legacy aliases."""

from __future__ import annotations

import json
import re
from pathlib import Path

from DefFileGenerator.catalog_service import (
    LEGACY_RANGE_ALIASES,
    regenerate_catalog_inis,
    resolve_legacy_range_alias,
    search_catalog,
    verify_catalog,
)
from DefFileGenerator.io_utils import iter_definition_csvs
from DefFileGenerator.semantics.auditor import (
    _read_definition_csv_rows,
    audit_csv_overlaps,
    audit_definition_file,
)

REPO_ROOT = Path(__file__).resolve().parents[1]
PROD_DIR = REPO_ROOT / "production"
CATALOG_DIR = REPO_ROOT / "catalog"


def test_production_catalog_json_scorecard_provenance_and_aliases() -> None:
    """Verify CATALOG.json preserves backward-compatible keys and embeds scorecards & provenance."""
    catalog_path = PROD_DIR / "CATALOG.json"
    assert catalog_path.is_file()
    payload = json.loads(catalog_path.read_text(encoding="utf-8"))

    for required_key in (
        "total_files",
        "prefixes",
        "manufacturers_count",
        "manufacturers",
        "items",
        "definitions",
        "scorecard_summary",
        "legacy_range_aliases",
    ):
        assert required_key in payload, f"Missing top-level key: {required_key}"

    assert payload["items"] == payload["definitions"]
    assert payload["total_files"] == len(payload["items"])
    assert payload["total_files"] >= 864

    valid_provenances = {
        "verified_primary",
        "sunspec_pics",
        "datasheet_reference",
        "legacy_unlinked",
    }
    expected_dims = {
        "syntax_and_pillars",
        "overlap_hygiene",
        "semantic_tags",
        "units_and_scaling",
        "verification_and_packing",
    }

    for item in payload["items"]:
        sc = item["quality_scorecard"]
        assert isinstance(sc["score"], int) and 0 <= sc["score"] <= 100
        assert sc["grade"] in {"A+", "A", "B", "C", "D", "F"}
        assert set(sc["dimensions"].keys()) == expected_dims
        assert sc["metrics"]["overlap_count"] == 0, (
            f"Unexpected overlap in CATALOG.json item {item['path']}"
        )
        assert item["source_provenance_status"] in valid_provenances

    summary = payload["scorecard_summary"]
    assert set(summary.keys()) >= {"production", "catalog"}
    prod_sum = summary["production"]
    cat_sum = summary["catalog"]
    assert prod_sum["total_files"] == payload["total_files"]
    assert prod_sum["genuine_overlaps_total"] == 0
    assert prod_sum["average_score"] >= 75.0
    assert sum(prod_sum["provenance_distribution"].values()) == prod_sum["total_files"]

    assert cat_sum["total_files"] == len(iter_definition_csvs(CATALOG_DIR))
    assert cat_sum["genuine_overlaps_total"] == 0
    assert cat_sum["average_score"] >= 75.0

    aliases = payload["legacy_range_aliases"]
    assert "Alan/india_Alan" in aliases
    assert "AnswerDrives/2009_WebdynSunPM" in aliases
    assert "Waaree/new" in aliases
    assert "Generic/Generic" in aliases


def test_auditor_distinguishes_valid_bitfield_views_from_genuine_collisions(
    tmp_path: Path,
) -> None:
    """Verify VALID_BITFIELD_VIEW is INFO while true overlaps remain ADDRESS_OVERLAP."""
    bitfield_ok = tmp_path / "INV_Test_BitfieldOK.csv"
    bitfield_ok.write_text(
        "Modbus;Inverter;Test;BitfieldOK;;;;;;;\r\n"
        "1;3;100;U16;;Status Word;;1.000000;0.000000;;4\r\n"
        "2;3;100_0_1;BITS;;Status Bit 0;;1.000000;0.000000;;4\r\n"
        "3;3;100_1_1;BITS;;Status Bit 1;;1.000000;0.000000;;4\r\n"
        "4;3;200;U16;;Packed Bytes;;1.000000;0.000000;;4\r\n"
        "5;3;200_0;U8;;Low Byte;;1.000000;0.000000;;4\r\n"
        "6;3;200_1;U8;;High Byte;;1.000000;0.000000;;4\r\n",
        encoding="utf-8",
        newline="",
    )
    rep_ok = audit_definition_file(bitfield_ok, strict_overlap=True)
    assert rep_ok.is_valid is True
    assert [i for i in rep_ok.issues if i.code == "ADDRESS_OVERLAP"] == []
    bf_issues = [i for i in rep_ok.issues if i.code == "VALID_BITFIELD_VIEW"]
    assert len(bf_issues) == 4
    assert all(i.severity == "INFO" for i in bf_issues)

    # Genuine collisions: U32 vs U16, U8_1 vs BITS bit 8, and BITS_0_16 vs BITS_0_1
    colliding = tmp_path / "INV_Test_Collisions.csv"
    colliding.write_text(
        "Modbus;Inverter;Test;Collisions;;;;;;;\r\n"
        "1;3;10;U32;;Wide Word;;1.000000;0.000000;;4\r\n"
        "2;3;11;U16;;Overlapping Word;;1.000000;0.000000;;4\r\n"
        "3;3;20;U16;;Parent Word;;1.000000;0.000000;;4\r\n"
        "4;3;20_1;U8;;High Byte;;1.000000;0.000000;;4\r\n"
        "5;3;20_8_1;BITS;;Colliding Bit 8;;1.000000;0.000000;;4\r\n"
        "6;3;30_0_16;BITS;;Full Word Mask;;1.000000;0.000000;;4\r\n"
        "7;3;30_0_1;BITS;;Bit 0 Collision;;1.000000;0.000000;;4\r\n",
        encoding="utf-8",
        newline="",
    )
    rep_bad = audit_definition_file(colliding, strict_overlap=True)
    assert rep_bad.is_valid is False
    ov_lines = {i.line for i in rep_bad.errors if i.code == "ADDRESS_OVERLAP"}
    assert ov_lines == {3, 6, 8}


def test_zero_genuine_address_overlaps_across_entire_production_and_catalog() -> None:
    """Enforce zero unresolved genuine ADDRESS_OVERLAP warnings across all published CSVs."""
    remaining: list[tuple[str, int, str]] = []
    for root in (PROD_DIR, CATALOG_DIR):
        for csv_path in iter_definition_csvs(root):
            issues = audit_csv_overlaps(_read_definition_csv_rows(csv_path), strict_overlap=False)
            for iss in issues:
                if iss.code == "ADDRESS_OVERLAP":
                    remaining.append((csv_path.relative_to(root).as_posix(), iss.line, iss.message))
    assert remaining == [], f"Found genuine ADDRESS_OVERLAP issues: {remaining[:10]}"


def test_legacy_range_aliases_and_catalog_parity() -> None:
    """Verify legacy range aliases resolve cleanly and catalog verify/INI check pass 100%."""
    assert "Alan/india_Alan" in LEGACY_RANGE_ALIASES
    assert resolve_legacy_range_alias("AnswerDrives", "2009_WebdynSunPM") is not None
    generic_alias = resolve_legacy_range_alias("ABB", "Generic", "Inverter")
    assert generic_alias is not None and "Generic Baseline" in generic_alias["canonical_label"]

    search_res = search_catalog(PROD_DIR, query="2009 WebdynSunPM")
    assert any(
        entry.filename == "INV_AnswerDrives_2009_WebdynSunPM_Generic.csv"
        for entry in search_res.entries
    )

    verify_res = verify_catalog(PROD_DIR, strict_crlf=True, check_ini_parity=True)
    assert verify_res.passed is True, verify_res.issues[:5]
    assert verify_res.invalid_csvs == 0
    assert verify_res.missing_inis == 0
    assert verify_res.stale_inis == 0
    assert verify_res.invalid_inis == 0

    regen_res = regenerate_catalog_inis(PROD_DIR, check_only=True)
    assert regen_res.stale == 0
    assert regen_res.errors == 0


def test_production_readme_traceability_and_readme_doc_parity() -> None:
    """Verify production/README.md keeps Source Documents traceability and README_DOC.md matches CATALOG.json."""
    readme_text = (PROD_DIR / "README.md").read_text(encoding="utf-8")
    assert "## Source Documents & Vendor Traceability" in readme_text
    assert "| Manufacturer | Categories | Indexed Sources | Linked Definitions |" in readme_text
    assert "| **Huawei** |" in readme_text

    catalog_data = json.loads((PROD_DIR / "CATALOG.json").read_text(encoding="utf-8"))
    by_file = {item["filename"]: item["registers"] for item in catalog_data["items"]}
    pat = re.compile(
        r"\|\s*\*\*([^*]+)\*\*\s*\|\s*`[^`]+`\s*\|\s*`(\d+)`\s*\|\s*\[`([^`]+\.csv)`\]"
    )
    stale: list[tuple[str, str, int, int | None]] = []
    for doc_path in sorted(PROD_DIR.glob("*/README_DOC.md")):
        for match in pat.finditer(doc_path.read_text(encoding="utf-8")):
            regs = int(match.group(2))
            fname = match.group(3)
            if by_file.get(fname) != regs:
                stale.append((str(doc_path), fname, regs, by_file.get(fname)))
    assert stale == [], f"Stale README_DOC.md entries: {stale}"


def test_generate_catalog_preserves_sources_traceability_section(tmp_path: Path) -> None:
    """Verify generate_definitions_catalog.generate_catalog does not strip Source Documents traceability."""
    from scripts import generate_definitions_catalog

    prod_dir = tmp_path / "production"
    sources_dir = tmp_path / "sources"
    csv_path = prod_dir / "Acme" / "M100" / "WebdynSunPM" / "MET_Acme_M100_Generic.csv"
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    csv_path.write_bytes(
        b"Modbus;Meter;Acme;M100;;;;;;;\r\n"
        b"1;3;10;U16;;Grid Voltage;U_AC_1;0.100000;0.000000;V;4\r\n"
    )
    sources_dir.mkdir(parents=True, exist_ok=True)
    (sources_dir / "MANIFEST.json").write_text(
        json.dumps(
            {
                "schema_version": "2.0.0",
                "documents": [
                    {
                        "manufacturer": "Acme",
                        "category": "Protocol",
                        "document_role": "primary_spec",
                        "relative_path": "sources/Acme/Acme_M100.pdf",
                        "definitions_generated": ["MET_Acme_M100_Generic.csv"],
                    }
                ],
            }
        ),
        encoding="utf-8",
    )

    readme_out, json_out = generate_definitions_catalog.generate_catalog(
        prod_dir=prod_dir,
        sources_dir=sources_dir,
    )
    first_readme = readme_out.read_bytes()
    first_json = json_out.read_bytes()
    text = first_readme.decode("utf-8")
    assert "## Source Documents & Vendor Traceability" in text
    assert "| **Acme** | Protocol | `1` | `1` |" in text

    readme_out2, json_out2 = generate_definitions_catalog.generate_catalog(
        prod_dir=prod_dir,
        sources_dir=sources_dir,
    )
    assert readme_out2.read_bytes() == first_readme
    assert json_out2.read_bytes() == first_json
