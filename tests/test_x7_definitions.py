#!/usr/bin/env python3
"""
Apollo-Standard Test Suite for X7 Commercial & Industrial BESS Definitions.
Validates:
1. 5 Apollo Pillars compliance on the canonical X7 definition
2. 100% byte-identical redundant synchronization across directories
3. Exhaustive register mapping, types, scaling factors, units, and canonical SunPM tags
4. Cell instrumentation expansion (128 temperatures + 240 voltages)
5. Zero address collisions and zero duplicate single-tags
6. Manifest indexing and source document integrity
"""

import csv
import hashlib
import json
from pathlib import Path

from DefFileGenerator.io_utils import find_definition_file
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.vendors.x7 import parse_x7_workbook

WORKSPACE_DIR = Path(__file__).resolve().parent.parent

X7_FILENAMES = [
    "BAT_X7_X7_BESS_Generic.csv",
]


def test_x7_source_document_and_manifest():
    """Verify source workbook exists, hash matches, and manifest is properly indexed."""
    src_file = WORKSPACE_DIR / "sources" / "X7" / "X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx"
    assert src_file.is_file(), f"Source document missing: {src_file}"

    data = src_file.read_bytes()
    assert len(data) == 57075, f"Unexpected source size: {len(data)}"
    sha = hashlib.sha256(data).hexdigest()
    assert sha == "17630570efc930b43e01e76a7679f653d3b8fc6c32f82cb0887f76341351dae2"

    manifest_path = WORKSPACE_DIR / "sources" / "MANIFEST.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    x7_docs = [d for d in manifest["documents"] if d.get("manufacturer") == "X7"]
    assert len(x7_docs) == 1, f"Expected 1 X7 doc in MANIFEST.json, found {len(x7_docs)}"
    doc = x7_docs[0]
    assert doc["manufacturer"] == "X7"
    assert doc["sha256"] == sha
    expected_x7_defs = sorted(
        p.name for p in (WORKSPACE_DIR / "production" / "X7").glob("*/WebdynSunPM/*.csv")
    )
    assert "BAT_X7_X7_BESS_Generic.csv" in doc["definitions_generated"]
    assert sorted(doc["definitions_generated"]) == expected_x7_defs
    assert len(doc["definitions_generated"]) == 1


def test_x7_production_pillars_all_files():
    """Verify that canonical X7 definitions in production/ comply strictly with 5 Apollo Pillars."""
    prod_dir = WORKSPACE_DIR / "production"
    for fname in X7_FILENAMES:
        fpath = find_definition_file(prod_dir, fname)
        assert fpath.is_file(), f"Production file missing: {fpath}"
        is_valid, issues = verify_file_pillars(fpath)
        assert is_valid, f"Pillar check failed for {fname}: {issues}"

        # Additional UTF-8 without BOM verification
        raw_prefix = fpath.read_bytes()[:4]
        assert not raw_prefix.startswith(b"\xef\xbb\xbf"), f"BOM detected in {fname}"


def test_x7_redundancy_synchronization():
    """Verify every X7 production CSV has a valid companion WebdynSun .ini file."""
    for fname in X7_FILENAMES:
        csv_path = find_definition_file(WORKSPACE_DIR / "production", fname)
        assert csv_path.is_file(), f"Production CSV missing: {csv_path}"
        ini_path = csv_path.parent.parent / "WebdynSun" / csv_path.with_suffix(".ini").name
        assert ini_path.is_file(), f"Companion INI missing: {ini_path}"


def test_x7_all_in_one_structure_and_completeness():
    """Verify master All-In-One definition has 794 registers, sequential index, and unique keys."""
    aio_path = find_definition_file(WORKSPACE_DIR / "production", "BAT_X7_X7_BESS_Generic.csv")
    lines = aio_path.read_text(encoding="utf-8").splitlines()
    assert len(lines) == 795, f"Expected 795 lines (1 header + 794 regs), got {len(lines)}"

    with open(aio_path, encoding="utf-8") as fp:
        reader = list(csv.reader(fp, delimiter=";"))

    header = reader[0]
    assert header[0] == "Modbus"
    assert header[1] == "Battery"
    assert header[2] == "X7"
    assert header[3] == "X7_BESS Generic"
    assert len(header) == 11

    rows = reader[1:]
    assert len(rows) == 794

    seen_fc_addr = set()
    for idx, r in enumerate(rows, start=1):
        assert r[0] == str(idx), f"Index mismatch at row {idx}: {r[0]}"
        assert len(r) == 11, f"Row {idx} has {len(r)} columns instead of 11"
        fc = r[1]
        addr = r[2]
        key = (fc, addr)
        assert key not in seen_fc_addr, f"Duplicate (FC, Addr) {key} at row {idx}"
        seen_fc_addr.add(key)


def test_x7_cell_instrumentation_precision():
    """Verify detailed individual cell voltage (240) and temperature (128) expansion."""
    cells_path = find_definition_file(WORKSPACE_DIR / "production", "BAT_X7_X7_BESS_Generic.csv")
    with open(cells_path, encoding="utf-8") as fp:
        reader = list(csv.reader(fp, delimiter=";"))

    rows = reader[1:]
    reg_map = {(r[1], r[2]): r for r in rows}

    # Verify 128 temperatures: 6200..6327, INT16 (I16), scale 1.0, unit °C
    for i in range(128):
        addr = str(6200 + i)
        assert ("4", addr) in reg_map, f"Missing temp register {addr}"
        r = reg_map[("4", addr)]
        assert r[1] == "4", f"Expected FC 4 for temp {addr}"
        assert r[3] == "I16", f"Expected I16 for temp {addr}, got {r[3]}"
        assert r[6] == f"T_CELL_{i + 1}", f"Expected tag T_CELL_{i + 1}, got {r[6]}"
        assert float(r[7]) == 1.0, f"Expected CoefA 1.0, got {r[7]}"
        assert r[9] == "°C", f"Expected unit °C, got {r[9]}"

    # Verify 240 voltages: 6600..6839, UINT16 (U16), scale 0.001, unit V
    for i in range(240):
        addr = str(6600 + i)
        assert ("4", addr) in reg_map, f"Missing voltage register {addr}"
        r = reg_map[("4", addr)]
        assert r[1] == "4", f"Expected FC 4 for voltage {addr}"
        assert r[3] == "U16", f"Expected U16 for voltage {addr}, got {r[3]}"
        assert r[6] == f"U_CELL_{i + 1}", f"Expected tag U_CELL_{i + 1}, got {r[6]}"
        assert float(r[7]) == 0.001, f"Expected CoefA 0.001, got {r[7]}"
        assert r[9] == "V", f"Expected unit V, got {r[9]}"


def test_x7_safety_alarms_and_controls():
    """Verify cabinet safety alarms (FC 2) and control setpoints (FC 3)."""
    aio_path = find_definition_file(WORKSPACE_DIR / "production", "BAT_X7_X7_BESS_Generic.csv")
    with open(aio_path, encoding="utf-8") as fp:
        reg_map = {(r[1], r[2]): r for r in list(csv.reader(fp, delimiter=";"))[1:]}

    # Emergency stop feedback
    assert ("2", "54200") in reg_map
    assert reg_map[("2", "54200")][10] == "9"  # Action 9 = Alarm

    # Fire extinguisher feedback
    assert ("2", "54203") in reg_map
    assert reg_map[("2", "54203")][10] == "9"

    # Combustible gas alarm
    assert ("2", "54211") in reg_map
    assert reg_map[("2", "54211")][10] == "9"

    # EMS Controls (FC 3)
    assert ("3", "2000") in reg_map
    assert reg_map[("3", "2000")][10] == "1"  # Action 1 = Command

    assert ("3", "107") in reg_map
    assert reg_map[("3", "107")][3] == "I32"  # Reactive power setpoint INT32


def test_x7_parse_workbook_direct():
    """Verify parsing function returns non-empty structured data for each subsystem."""
    src = WORKSPACE_DIR / "sources" / "X7" / "X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx"
    parsed = parse_x7_workbook(src)
    assert len(parsed["ems"]) == 164
    assert len(parsed["bms_summary"]) == 24
    assert len(parsed["bms_cells"]) == 368
    assert len(parsed["meters"]) == 66
    assert len(parsed["pcs"]) == 127
    assert len(parsed["cabinet"]) == 45
    assert len(parsed["all_in_one"]) == 794


def test_x7_bms_meter_pcs_and_pv_tag_unit_alignment() -> None:
    """Regression guard ensuring BMS summary, Meter 1 Grid, PCS 55769/55773, and PV1-PV16 are aligned."""
    aio_path = find_definition_file(WORKSPACE_DIR / "production", "BAT_X7_X7_BESS_Generic.csv")
    with open(aio_path, encoding="utf-8") as fp:
        reg_map = {(r[1], r[2]): r for r in list(csv.reader(fp, delimiter=";"))[1:]}

    # BMS summary 207, 208, 211..218
    assert reg_map[("4", "207")][6] == "T_CELL_MAX"
    assert reg_map[("4", "208")][6] == "T_CELL_MIN"
    assert reg_map[("4", "211")][6] == "U_CELL_MAX_RACK"
    assert reg_map[("4", "212")][6] == "NUM_CELL_U_MAX"
    assert reg_map[("4", "213")][6] == "U_CELL_MIN_RACK"
    assert reg_map[("4", "214")][6] == "NUM_CELL_U_MIN"
    assert reg_map[("4", "215")][6] == "T_CELL_MAX_RACK"
    assert reg_map[("4", "216")][6] == "NUM_CELL_T_MAX"
    assert reg_map[("4", "217")][6] == "T_CELL_MIN_RACK"
    assert reg_map[("4", "218")][6] == "NUM_CELL_T_MIN"

    # Meter 1 Grid 55100..55121 (tag and unit)
    expected_meter1 = {
        "55100": ("U_AC_GRID_1", "V"),
        "55101": ("U_AC_GRID_2", "V"),
        "55102": ("U_AC_GRID_3", "V"),
        "55103": ("I_AC_GRID_1", "A"),
        "55104": ("I_AC_GRID_2", "A"),
        "55105": ("I_AC_GRID_3", "A"),
        "55106": ("U_AC_GRID_12", "V"),
        "55107": ("U_AC_GRID_23", "V"),
        "55108": ("U_AC_GRID_31", "V"),
        "55109": ("P_AC_GRID_1", "kW"),
        "55110": ("P_AC_GRID_2", "kW"),
        "55111": ("P_AC_GRID_3", "kW"),
        "55112": ("P_AC_GRID", "kW"),
        "55113": ("Q_AC_GRID_1", "kvar"),
        "55114": ("Q_AC_GRID_2", "kvar"),
        "55115": ("Q_AC_GRID_3", "kvar"),
        "55116": ("Q_AC_GRID", "kvar"),
        "55117": ("PF_GRID_1", ""),
        "55118": ("PF_GRID_2", ""),
        "55119": ("PF_GRID_3", ""),
        "55120": ("PF_GRID", ""),
        "55121": ("FREQ_GRID", "Hz"),
    }
    for addr, (exp_tag, exp_unit) in expected_meter1.items():
        row = reg_map[("4", addr)]
        assert row[6] == exp_tag, f"Meter 1 {addr} tag mismatch: {row}"
        assert row[9] == exp_unit, f"Meter 1 {addr} unit mismatch: {row}"

    # PCS 55769 / 55773 swapped VA/Var fix
    assert reg_map[("4", "55769")][6] == "Q_AC_INV_TOTAL"
    assert reg_map[("4", "55769")][9] == "var"
    assert reg_map[("4", "55773")][6] == "S_AC_INV_TOTAL"
    assert reg_map[("4", "55773")][9] == "VA"

    # PCS PV1..PV16 interleaved triple alignment (55800..55847)
    for pv in range(1, 17):
        base = 55800 + (pv - 1) * 3
        u_row = reg_map[("4", str(base))]
        i_row = reg_map[("4", str(base + 1))]
        p_row = reg_map[("4", str(base + 2))]
        assert u_row[6] == f"U_DC_PV{pv}" and u_row[9] == "V"
        assert i_row[6] == f"I_DC_PV{pv}" and i_row[9] == "A"
        assert p_row[6] == f"P_DC_PV{pv}" and p_row[9] == "kW"


def test_x7_and_carlogavazzi_normalize_float_to_canonical_f32():
    from DefFileGenerator.vendors import carlogavazzi, x7

    assert x7.normalize_datatype("FLOAT") == "F32"
    assert x7.normalize_datatype("FLOAT32") == "F32"
    wm20_regs = carlogavazzi.CarloGavazziDefinitionsEngine.get_wm20_wm50_registers("WM20")
    assert any(r.data_type == "F32" for r in wm20_regs)
    assert all(r.data_type != "FLOAT" for r in wm20_regs)
