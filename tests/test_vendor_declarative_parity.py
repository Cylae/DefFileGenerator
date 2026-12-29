"""Parity, declarative JSON loading, canonical tag, and backward-compatibility tests.

Covers Phase 4 Stream 4.1 refactored modules:
- DefFileGenerator/vendors/sma.py + data/sma.json
- DefFileGenerator/vendors/mars.py + data/mars.json
- DefFileGenerator/vendors/x7.py + data/x7.json
- DefFileGenerator/vendors/dyness.py + data/dyness.json
- DefFileGenerator/vendors/foxess.py + data/foxess.json
- DefFileGenerator/range_consolidator.py + data/range_consolidator.json
- DefFileGenerator/vendors/solar_bess_maps.py
"""

from __future__ import annotations

import csv
import hashlib
import importlib.resources
import inspect
import json
import re
from pathlib import Path

import pytest

from DefFileGenerator.production_governor import verify_file_pillars

REPO_ROOT = Path(__file__).resolve().parents[1]
LEGACY_BAT_TAG_RE = re.compile(r"\b(I_BAT|P_BAT|V_BAT)\b")


@pytest.mark.parametrize(
    "json_name",
    (
        "sma.json",
        "mars.json",
        "x7.json",
        "dyness.json",
        "foxess.json",
        "range_consolidator.json",
    ),
)
def test_declarative_vendor_json_resources_load_via_importlib(json_name: str) -> None:
    resource = importlib.resources.files("DefFileGenerator.vendors").joinpath(f"data/{json_name}")
    assert resource.is_file(), f"Missing packaged declarative JSON: data/{json_name}"
    payload = json.loads(resource.read_text(encoding="utf-8"))
    assert isinstance(payload, dict) and payload


@pytest.mark.parametrize(
    ("field", "replacement"),
    [
        ("valid_prefixes", "INV"),
        ("valid_prefixes", ["INV", "INV", "OTH"]),
        ("legacy_range_prefix", ""),
        ("prefix_priority", {"INV": True}),
        ("prefix_priority", {"INV": 10**350}),
        ("prefix_to_category", {"OTH": "Other"}),
        ("category_to_prefix", {"meter": "UNKNOWN"}),
        ("category_to_prefix", {"inverter": "BAT"}),
        ("manufacturer_aliases", {"alias": "../escape"}),
        ("filename_prefix_overrides", [{"prefixes": [""], "manufacturer": "Test"}]),
        ("direct_manufacturer_ranges", {"X7": r"C:\other"}),
        ("foxess_range_rules", []),
        ("foxess_range_rules", [{"range": "Test", "regex": "["}]),
        ("foxess_range_rules", [{"range": "Test", "regex": "X{4294967296}"}]),
        ("mars_range_rules", [{"range": "Test", "all_any_of": ["RACK"]}]),
        ("mars_range_rules", [{"range": "Test", "all_of": []}]),
        ("vendor_range_rules", {"SMA": [{"range": "Test", "any_of": "ABC"}]}),
        ("vendor_range_rules", {"SMA": [{"range": "Test"}]}),
        ("vendor_range_rules", {"SMA": []}),
        ("generic_range_rules", [["ABC"]]),
        ("generic_range_rules", [["ABC", "NUL.txt"]]),
        ("protected_intentional_ranges", {"FoxESS": "H3"}),
        ("protected_intentional_ranges", {}),
        ("preferred_subdirs", [".."]),
        ("preferred_subdirs", [r"folder\escape"]),
        ("preferred_subdirs", ["C:other"]),
        ("unexpected_field", 1),
    ],
)
def test_consolidator_rejects_invalid_config(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, field: str, replacement: object
) -> None:
    from DefFileGenerator import range_consolidator

    relative = "data/range_consolidator.json"
    resource = importlib.resources.files("DefFileGenerator.vendors").joinpath(relative)
    data = json.loads(resource.read_text(encoding="utf-8"))
    if field in {"prefix_priority", "category_to_prefix"}:
        data[field].update(replacement)
    else:
        data[field] = replacement
    (tmp_path / "data").mkdir()
    (tmp_path / relative).write_text(json.dumps(data), encoding="utf-8")
    monkeypatch.setattr(importlib.resources, "files", lambda package: tmp_path)
    with pytest.raises(ValueError, match=field):
        range_consolidator._load_consolidator_data.__wrapped__()


def test_consolidator_rejects_duplicate_nested_keys(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from DefFileGenerator import range_consolidator

    (tmp_path / "data").mkdir()
    (tmp_path / "data/range_consolidator.json").write_text(
        '{"manufacturer_aliases": {"alias": "First", "alias": "Second"}}', encoding="utf-8"
    )
    monkeypatch.setattr(importlib.resources, "files", lambda package: tmp_path)
    with pytest.raises(ValueError, match="duplicate.*alias"):
        range_consolidator._load_consolidator_data.__wrapped__()


def test_zero_legacy_bat_tag_literals_in_refactored_sources_and_jsons() -> None:
    files_to_check = (
        REPO_ROOT / "DefFileGenerator" / "vendors" / "sma.py",
        REPO_ROOT / "DefFileGenerator" / "vendors" / "data" / "sma.json",
        REPO_ROOT / "DefFileGenerator" / "vendors" / "dyness.py",
        REPO_ROOT / "DefFileGenerator" / "vendors" / "data" / "dyness.json",
        REPO_ROOT / "DefFileGenerator" / "vendors" / "solar_bess_maps.py",
    )
    for path in files_to_check:
        text = path.read_text(encoding="utf-8")
        matches = LEGACY_BAT_TAG_RE.findall(text)
        assert not matches, f"Legacy BAT tag literal(s) {matches} found in {path.name}"


def test_backward_compatible_symbols_and_signatures() -> None:
    from DefFileGenerator import range_consolidator
    from DefFileGenerator.vendors import dyness, foxess, mars, sma, x7

    # SMA
    assert callable(sma.normalize_sma_unit)
    assert callable(sma.write_sma_csv)
    assert callable(sma.build_sma_stp_125_70_rows)
    assert callable(sma.parse_sma_parameterlist_html)
    assert callable(sma.clean_and_enrich_raw_file)
    assert callable(sma.get_all_sma_targets)
    assert callable(sma.generate_all_sma_definitions)
    assert hasattr(sma, "SmaHtmlTableParser")

    # Mars
    assert isinstance(mars.CANONICAL_MARS_RANGES, tuple)
    assert len(mars.CANONICAL_MARS_RANGES) == 8
    assert isinstance(mars._PCS_TAG_MAP, dict) and mars._PCS_TAG_MAP[16] == "P_AC"
    assert isinstance(mars._BANK_TAG_MAP, dict) and mars._BANK_TAG_MAP[5002] == "I_DC"
    assert isinstance(mars._RACK_TAG_MAP, dict) and mars._RACK_TAG_MAP[3] == "I_DC"
    assert isinstance(mars._METER_TAG_MAP, dict) and mars._METER_TAG_MAP[10020] == "P_AC"
    assert isinstance(mars._PV_TAG_MAP, dict) and mars._PV_TAG_MAP[25016] == "P_AC"

    # X7
    assert isinstance(x7.UNIT_MAP, dict) and x7.UNIT_MAP["kW"] == "kW"
    assert callable(x7.normalize_unit)
    assert callable(x7.normalize_datatype)
    assert callable(x7.compute_coefficients)
    assert callable(x7.parse_x7_workbook)
    assert callable(x7.generate_all_x7_definitions)
    assert callable(x7.deploy_redundant_definitions)

    # Dyness
    for name in (
        "DynessDefinitionGenerator",
        "DynessProtocolParser",
        "clean_text",
        "generate_dyness_definitions",
        "parse_coeff_and_unit",
    ):
        assert hasattr(dyness, name)

    # FoxESS
    assert isinstance(foxess.CANONICAL_FOXESS_RANGES, tuple)
    assert len(foxess.CANONICAL_FOXESS_RANGES) == 10
    assert isinstance(foxess.UPSTREAM_RANGE_SPECS, dict)
    assert "H1_G1_AC1" in foxess.UPSTREAM_RANGE_SPECS
    assert callable(foxess.validate_foxess_catalog)
    assert callable(foxess.generate_all_foxess_ranges)

    # Range Consolidator
    assert isinstance(range_consolidator.VALID_PREFIXES, tuple)
    assert isinstance(range_consolidator.PREFIX_PRIORITY, dict)
    assert isinstance(range_consolidator.PREFIX_TO_CATEGORY, dict)
    assert isinstance(range_consolidator.MANUFACTURER_ALIASES, dict)
    assert isinstance(range_consolidator.PROTECTED_INTENTIONAL_RANGES, dict)
    sig = inspect.signature(range_consolidator.resolve_consolidated_source)
    assert sig.parameters["preferred_subdirs"].default == (
        "production",
        "tagged_definitions",
        "Definitions",
        "generated_definitions",
    )


def test_alphaess_smile_t30_emits_canonical_dc_tags_without_legacy_bat(tmp_path: Path) -> None:
    from DefFileGenerator.vendors.solar_bess_maps import (
        SOLAR_BESS_SPECS,
        SolarBessEngine,
        extract_profile_points,
    )

    alpha_spec = next(s for s in SOLAR_BESS_SPECS if s.vendor == "AlphaESS")
    pts = {(p.fc, p.address): p for p in extract_profile_points(REPO_ROOT, alpha_spec)}
    assert pts[(3, 0x0100)].tag == "U_BAT"
    assert pts[(3, 0x0101)].tag == "I_DC"
    assert pts[(3, 0x0102)].tag == "SOC"
    assert pts[(3, 0x0126)].tag == "P_DC"

    # Generate only AlphaESS via filtered SOLAR_BESS_SPECS check using SolarBessEngine on full set
    # or validate extracted points directly + CSV output on single pass
    out = tmp_path / "sb"
    generated = SolarBessEngine(REPO_ROOT).generate_all(output_root=out)
    alpha_csv = generated["AlphaESS/SMILE_T30"]
    ok, issues = verify_file_pillars(alpha_csv, strict_crlf=True)
    assert ok, issues
    rows = list(csv.reader(alpha_csv.open(encoding="utf-8", newline=""), delimiter=";"))[1:]
    tags = {r[6] for r in rows if r[6]}
    assert not (tags & {"I_BAT", "P_BAT", "V_BAT"})
    assert {"I_DC", "P_DC", "U_BAT", "SOC"} <= tags


def test_sma_and_dyness_emit_zero_legacy_bat_tags_and_pass_pillars(tmp_path: Path) -> None:
    from DefFileGenerator.vendors.dyness import generate_dyness_definitions
    from DefFileGenerator.vendors.sma import generate_all_sma_definitions

    dyness_src = next((REPO_ROOT / "sources" / "Dyness").glob("*.csv"))
    dyn_out = generate_dyness_definitions(dyness_src, tmp_path / "dyness")
    assert len(dyn_out) == 4
    for csv_path in dyn_out.values():
        ok, issues = verify_file_pillars(csv_path, strict_crlf=True)
        assert ok, issues
        rows = list(csv.reader(csv_path.open(encoding="utf-8", newline=""), delimiter=";"))[1:]
        tags = {r[6] for r in rows if r[6]}
        assert not (tags & {"I_BAT", "P_BAT", "V_BAT"})
        assert {"U_DC", "I_DC", "P_DC"} <= tags

    sma_out = generate_all_sma_definitions(REPO_ROOT, output_root=tmp_path / "sma")
    assert len(sma_out) == 28
    for fname, csv_path in sma_out.items():
        ok, issues = verify_file_pillars(csv_path, strict_crlf=True)
        assert ok, (fname, issues)
        rows = list(csv.reader(csv_path.open(encoding="utf-8", newline=""), delimiter=";"))[1:]
        tags = {r[6] for r in rows if r[6]}
        assert not (tags & {"I_BAT", "P_BAT", "V_BAT"}), f"Legacy tag in {fname}"

    # Verify canonical DC tags on SMA storage & webbox profiles
    scs_rows = {
        r[2]: r[6]
        for r in list(
            csv.reader(
                sma_out["INV_SMA_SunnyCentral_Storage.csv"].open(encoding="utf-8", newline=""),
                delimiter=";",
            )
        )[1:]
    }
    assert scs_rows["30855"] == "I_DC"
    assert scs_rows["30857"] == "P_DC"

    webbox_rows = {
        r[2]: r[6]
        for r in list(
            csv.reader(
                sma_out["INV_SMA_SC_Webbox.csv"].open(encoding="utf-8", newline=""),
                delimiter=";",
            )
        )[1:]
    }
    assert webbox_rows["30843"] == "I_DC"
    assert webbox_rows["31791"] == ""


def test_mars_x7_foxess_and_consolidator_deterministic_parity(tmp_path: Path) -> None:
    from DefFileGenerator.range_consolidator import (
        canonical_manufacturer,
        canonical_range,
        consolidate_directory,
    )
    from DefFileGenerator.vendors.foxess import generate_all_foxess_ranges
    from DefFileGenerator.vendors.mars import (
        generate_mars_production_catalog,
        generate_mars_requested_definitions,
    )
    from DefFileGenerator.vendors.x7 import generate_all_x7_definitions

    # Range consolidator rules parity
    assert canonical_manufacturer("Fox_ESS") == "FoxESS"
    assert canonical_manufacturer("Mars-Renewable") == "MarsRenewable"
    assert canonical_range("FoxESS", "INV_FoxESS_P3_H3_Smart_Common_Generic.csv") == (
        "P3_H3_Smart_Common"
    )
    assert canonical_range("MarsRenewable", "MarsRenewable_PCS-Bank-Rack.csv") == (
        "LocalController_PCS_Bank"
    )
    assert canonical_range("SMA", "INV_SMA_STP_X.csv") == "Sunny_Tripower_X"

    # Mars requested + production double pass
    mars_xlsx = next((REPO_ROOT / "sources" / "MarsRenewable").glob("*.xlsx"))
    m1 = generate_mars_requested_definitions(mars_xlsx, tmp_path / "m1")
    m2 = generate_mars_requested_definitions(mars_xlsx, tmp_path / "m2")
    assert set(m1) == set(m2) and len(m1) == 13
    for k in m1:
        assert (
            hashlib.sha256(m1[k].read_bytes()).digest()
            == hashlib.sha256(m2[k].read_bytes()).digest()
        )

    mp1 = generate_mars_production_catalog(mars_xlsx, tmp_path / "mp1")
    mp2 = generate_mars_production_catalog(mars_xlsx, tmp_path / "mp2")
    assert set(mp1) == set(mp2) and len(mp1) == 8
    for k in mp1:
        assert mp1[k].read_bytes() == mp2[k].read_bytes()
        ok, issues = verify_file_pillars(mp1[k], strict_crlf=True)
        assert ok, (k, issues)

    # X7 double pass
    x7_xlsx = next((REPO_ROOT / "sources" / "X7").glob("*.xlsx"))
    x1 = generate_all_x7_definitions(x7_xlsx, tmp_path / "x1")
    x2 = generate_all_x7_definitions(x7_xlsx, tmp_path / "x2")
    assert set(x1) == set(x2) and len(x1) == 7
    for k in x1:
        assert x1[k].read_bytes() == x2[k].read_bytes()
        ok, issues = verify_file_pillars(x1[k], strict_crlf=True)
        assert ok, (k, issues)

    # FoxESS double pass
    f1_dir = tmp_path / "f1"
    f2_dir = tmp_path / "f2"
    f1_dir.mkdir()
    f2_dir.mkdir()
    f1 = generate_all_foxess_ranges([f1_dir])
    f2 = generate_all_foxess_ranges([f2_dir])
    assert set(f1) == set(f2) and len(f1) == 5
    for k in f1:
        assert f1[k].read_bytes() == f2[k].read_bytes()
        ok, issues = verify_file_pillars(f1[k], strict_crlf=True)
        assert ok, (k, issues)

    # Consolidate Mars requested into canonical ranges
    stats = consolidate_directory(tmp_path / "m1")
    assert stats["output_csvs"] > 0 and stats["ini_valid"] == stats["output_csvs"]


def test_cached_json_loaders_are_deeply_immutable_and_isolated() -> None:
    """Cached JSON loaders must reject mutation and isolate public mutable copies."""
    from types import MappingProxyType

    from DefFileGenerator import range_consolidator
    from DefFileGenerator.vendors import dyness, foxess, mars, sma, x7

    loaders = (
        range_consolidator._load_consolidator_data,
        dyness._load_dyness_data,
        foxess._load_foxess_data,
        mars._load_mars_data,
        sma._load_sma_data,
        x7._load_x7_data,
    )

    def _assert_frozen_tree(node: object) -> None:
        if isinstance(node, MappingProxyType):
            with pytest.raises(TypeError):
                node["__poison__"] = "bad"  # type: ignore[index]
            for val in node.values():
                _assert_frozen_tree(val)
        elif isinstance(node, tuple):
            assert not isinstance(node, list)
            for item in node:
                _assert_frozen_tree(item)
        else:
            assert not isinstance(node, (dict, list)), f"Mutable container leaked: {type(node)}"

    for loader in loaders:
        payload = loader()
        assert isinstance(payload, MappingProxyType)
        _assert_frozen_tree(payload)

    # Mutating foxess.UPSTREAM_RANGE_SPECS (top-level or nested) must not poison cached JSON
    assert isinstance(foxess.UPSTREAM_RANGE_SPECS, dict)
    orig_prefix = foxess.UPSTREAM_RANGE_SPECS["H1_G1_AC1"]["prefix"]
    orig_profiles = list(foxess.UPSTREAM_RANGE_SPECS["H1_G1_AC1"]["profiles"])
    try:
        foxess.UPSTREAM_RANGE_SPECS["H1_G1_AC1"]["prefix"] = "POISON"
        foxess.UPSTREAM_RANGE_SPECS["H1_G1_AC1"]["profiles"].append("POISON_PROFILE")
        cached = foxess._load_foxess_data()["upstream_range_specs"]["H1_G1_AC1"]
        assert cached["prefix"] == orig_prefix
        assert list(cached["profiles"]) == orig_profiles
    finally:
        foxess.UPSTREAM_RANGE_SPECS["H1_G1_AC1"]["prefix"] = orig_prefix
        foxess.UPSTREAM_RANGE_SPECS["H1_G1_AC1"]["profiles"][:] = orig_profiles

    # Mutating public row builder outputs must not affect subsequent calls or cached JSON
    sb_rows = sma.build_sma_sunny_boy_rows()
    orig_name = sb_rows[0]["name"]
    sb_rows[0]["name"] = "POISONED_ROW"
    sb_rows.append({"fc": "3", "address": "99999"})
    fresh_sb_rows = sma.build_sma_sunny_boy_rows()
    assert fresh_sb_rows[0]["name"] == orig_name
    assert len(fresh_sb_rows) == len(sb_rows) - 1
    assert sma._load_sma_data()["build_sma_sunny_boy_rows"][0]["name"] == orig_name
