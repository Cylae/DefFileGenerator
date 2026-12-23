"""Multi-vendor SunSpec PICS compiler for SHA-256 archived conformance workbooks.

Supports both self-describing PICS sheets (with inline Type/Units/SF columns)
and compact PICS sheets cross-checked against the archived SunSpec reference
model tables. Enforces 0-based PDU addressing, zero placeholders, non-overlapping
register spans, fixed vs. dynamic scale factors, and read-only Action=4.
"""

from __future__ import annotations

import hashlib
import io
import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl

from DefFileGenerator.def_gen import _PLACEHOLDER_NAME, Generator
from DefFileGenerator.extractor import _check_excel_archive, _read_excel_data
from DefFileGenerator.sunspec.generator import TYPE_MAPPING
from DefFileGenerator.vendors._base import BaseProductionVendorEngine, ModbusRegisterDef

_REF_WORKBOOK = "sources/Delta/Delta-Sunspec protocol_v1.23_20220906.xlsx"
_TYPES: dict[str, str] = {
    **TYPE_MAPPING,
    "count": "U16",
    "acc32": "U32",
    "acc64": "U64",
    "uint64": "U64",
    "bitfield16": "U16",
    "bitfield32": "U32",
    "enum16": "U16",
    "sunssf": "I16",
}
_TYPE_WORDS: dict[str, int] = {
    "U16": 1,
    "I16": 1,
    "U32": 2,
    "I32": 2,
    "F32": 2,
    "U64": 4,
    "I64": 4,
    "F64": 4,
}
_STRING_WORDS: dict[str, int] = {
    "Mn": 16,
    "Md": 16,
    "Opt": 8,
    "Vr": 8,
    "SN": 16,
    "IDStr": 8,
}
_TAGS: dict[str, str] = {
    "Mn": "MANUFACTURER",
    "Md": "MODEL",
    "SN": "SERIAL",
    "DA": "UNIT_ID",
    "A": "I_AC",
    "AphA": "I_AC_1",
    "AphB": "I_AC_2",
    "AphC": "I_AC_3",
    "PPVphAB": "U_AC_L1L2",
    "PPVphBC": "U_AC_L2L3",
    "PPVphCA": "U_AC_L3L1",
    "PhVphA": "U_AC_1",
    "PhVphB": "U_AC_2",
    "PhVphC": "U_AC_3",
    "W": "P_AC",
    "VA": "S_AC",
    "VAr": "Q_AC",
    "Hz": "FREQ",
    "PF": "PF",
    "WH": "E_TOT",
    "TmpCab": "TEMP_INT",
    "St": "STATE",
    "WRtg": "P_RATED",
    "Ris": "R_ISO",
    "DCA": "I_DC",
    "DCV": "U_DC",
    "DCW": "P_DC",
}
_MPPT_TAGS: dict[str, str] = {"DCA": "I_DC_MPPT", "DCV": "U_DC_MPPT", "DCW": "P_DC_MPPT"}


@dataclass(frozen=True)
class PicsSpec:
    """Declarative specification for one PICS profile."""

    manufacturer: str
    model: str
    category: str
    filename: str
    source_rel: str
    models: tuple[int, ...]


PICS_SPECS: tuple[PicsSpec, ...] = (
    # ABB self-describing PVS series
    PicsSpec(
        "ABB",
        "PVS_10_33_SunSpec",
        "Inverter",
        "INV_ABB_PVS_10_33_SunSpec.csv",
        "sources/ABB/SUNSPEC_PVS-10_12.5_15_20_30_33_PICS_Rev_001.xlsx",
        (1, 103, 120, 121, 122, 160),
    ),
    PicsSpec(
        "ABB",
        "SunSpec_Controls",
        "Inverter",
        "INV_ABB_SunSpec_Controls.csv",
        "sources/ABB/SUNSPEC_PVS-10_12.5_15_20_30_33_PICS_Rev_001.xlsx",
        (123,),
    ),
    PicsSpec(
        "ABB",
        "PVS_50_60_SunSpec",
        "Inverter",
        "INV_ABB_PVS_50_60_SunSpec.csv",
        "sources/ABB/SUNSPEC_PVS-50_60_PICS_Rev_3.xlsx",
        (1, 103, 120, 121, 122, 160),
    ),
    PicsSpec(
        "ABB",
        "PVS_100_120_SunSpec",
        "Inverter",
        "INV_ABB_PVS_100_120_SunSpec.csv",
        "sources/ABB/SUNSPEC_PVS-100_120_PICS_Rev_005.xlsx",
        (1, 103, 120, 121, 122, 160),
    ),
    PicsSpec(
        "ABB",
        "PVS_100_120_Strings",
        "Inverter",
        "INV_ABB_PVS_100_120_Strings.csv",
        "sources/ABB/SUNSPEC_PVS-100_120_PICS_Rev_005.xlsx",
        (403,),
    ),
    PicsSpec(
        "ABB",
        "PVS_175_SunSpec",
        "Inverter",
        "INV_ABB_PVS_175_SunSpec.csv",
        "sources/ABB/SUNSPEC_PVS-175_PICS_Rev_003.xlsx",
        (1, 103, 120, 121, 122, 160),
    ),
    # Reference-table PICS across ABB TRIO, Deye, Solis, SMA, GoodWe, Kaco
    PicsSpec(
        "ABB",
        "TRIO_50_SunSpec",
        "Inverter",
        "INV_ABB_TRIO_50_SunSpec.csv",
        "sources/ABB/ABB_TRIO-50.0-TM-OUTD_SunSpec_RTU_PICS.xlsx",
        (1, 103, 120, 121, 122, 160),
    ),
    PicsSpec(
        "Deye",
        "SUN_0820_SunSpec",
        "Inverter",
        "INV_Deye_SUN_0820_SunSpec.csv",
        "sources/Deye/Sunspec-PICS-DEYE-SUN-0820.xlsx",
        (1, 103, 120, 121, 122),
    ),
    PicsSpec(
        "Deye",
        "SUN_0820_Controls",
        "Inverter",
        "INV_Deye_SUN_0820_Controls.csv",
        "sources/Deye/Sunspec-PICS-DEYE-SUN-0820.xlsx",
        (123,),
    ),
    PicsSpec(
        "Solis",
        "Solis_25_66K_SunSpec",
        "Inverter",
        "INV_Solis_Solis_25_66K_SunSpec.csv",
        "sources/Solis/sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.xlsx",
        (1, 103, 120, 121, 122),
    ),
    PicsSpec(
        "Solis",
        "Solis_25_66K_Controls",
        "Inverter",
        "INV_Solis_Solis_25_66K_Controls.csv",
        "sources/Solis/sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.xlsx",
        (123,),
    ),
    PicsSpec(
        "SMA",
        "CORE2_STP_110_60_SunSpec",
        "Inverter",
        "INV_SMA_CORE2_STP_110_60_SunSpec.csv",
        "sources/SMA/CORE2_STP_110-60_Sunspec_Modbus_Model_PICS_Overview_V12.xlsx",
        (1, 103, 120, 121, 122, 160),
    ),
    PicsSpec(
        "SMA",
        "CORE2_STP_110_60_Controls",
        "Inverter",
        "INV_SMA_CORE2_STP_110_60_Controls.csv",
        "sources/SMA/CORE2_STP_110-60_Sunspec_Modbus_Model_PICS_Overview_V12.xlsx",
        (123,),
    ),
    PicsSpec(
        "GoodWe",
        "ThreePhase_SunSpec",
        "Inverter",
        "INV_GoodWe_ThreePhase_SunSpec.csv",
        "sources/GoodWe/GOODWE_three_phase_grid-tied_inverter_PICS.xlsx",
        (1, 103, 120, 121, 122, 160),
    ),
    PicsSpec(
        "GoodWe",
        "ThreePhase_Controls",
        "Inverter",
        "INV_GoodWe_ThreePhase_Controls.csv",
        "sources/GoodWe/GOODWE_three_phase_grid-tied_inverter_PICS.xlsx",
        (123,),
    ),
    PicsSpec(
        "Kaco",
        "NX3_G2_G3_SunSpec",
        "Inverter",
        "INV_Kaco_NX3_G2_G3_SunSpec.csv",
        "sources/Kaco/SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx",
        (1, 103, 120, 121, 160),
    ),
    PicsSpec(
        "Kaco",
        "NX3_G2_G3_Controls",
        "Inverter",
        "INV_Kaco_NX3_G2_G3_Controls.csv",
        "sources/Kaco/SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx",
        (123,),
    ),
)

_RefRow = tuple[int, int, str, str, str, str]  # (offset, words, name, kind, unit, sf)


def _load_verified_workbook(path: Path, digest: str) -> openpyxl.Workbook:
    data = _read_excel_data(str(path))
    if hashlib.sha256(data).hexdigest() != digest:
        raise ValueError(f"Unverified SunSpec PICS source: {path.name}")
    _check_excel_archive(data)
    return openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)


def _load_reference_models(path: Path, digest: str) -> dict[int, dict[int, _RefRow]]:
    book = _load_verified_workbook(path, digest)
    ref: dict[int, dict[int, _RefRow]] = {}
    try:
        for sheet in book:
            if not sheet.title.isdecimal():
                continue
            mid = int(sheet.title)
            table: dict[int, _RefRow] = {}
            for row in sheet.iter_rows(min_row=2, max_row=512, max_col=11, values_only=True):
                if type(row[0]) is not int or type(row[2]) is not int or not row[3]:
                    continue
                table[row[0]] = (
                    row[0],
                    row[2],
                    str(row[3]).strip(),
                    str(row[7] or "").strip().casefold(),
                    str(row[8] or "").strip(),
                    str(row[9] or "").strip(),
                )
            if table:
                ref[mid] = table
    finally:
        book.close()
    return ref


def _extract_symbol(raw_point: Any) -> str:
    text = str(raw_point or "").strip()
    if "(" in text and text.endswith(")"):
        return text.rsplit("(", 1)[-1][:-1].strip()
    return text


def _parse_model_sheet(
    ws: Any,
    mid: int,
    ref_table: dict[int, _RefRow] | None,
    addr_shift: int,
) -> list[ModbusRegisterDef]:
    header_raw = next(ws.iter_rows(min_row=1, max_row=1, max_col=14, values_only=True), ())
    col_map = {str(h).strip(): idx for idx, h in enumerate(header_raw) if h is not None}
    if "Address" not in col_map or "Value" not in col_map:
        raise ValueError(f"Unsupported PICS header in model {mid}: {header_raw[:8]}")
    addr_i = col_map["Address"]
    val_i = col_map["Value"]
    rw_i = col_map.get("R/W")
    name_i = col_map.get("Name", col_map.get("Point"))
    index_i = col_map.get("Index")
    type_i = col_map.get("Type")
    unit_i = col_map.get("Units")
    sf_i = col_map.get("SF")
    if name_i is None:
        raise ValueError(f"Missing Name/Point column in model {mid}")

    raw_rows: list[tuple[Any, ...]] = []
    for r in ws.iter_rows(min_row=2, max_row=512, max_col=14, values_only=True):
        if len(r) > addr_i and type(r[addr_i]) is int:
            raw_rows.append(r)
    if len(raw_rows) < 2:
        raise ValueError(f"Empty model {mid}")

    base = int(raw_rows[0][addr_i]) + addr_shift
    scales: dict[str, int] = {}
    for r in raw_rows:
        sym = _extract_symbol(r[name_i])
        val = r[val_i]
        if sym.endswith("_SF") and type(val) is int and -6 <= val <= 6:
            scales[sym] = val

    regs: list[ModbusRegisterDef] = []
    end = base
    for r in raw_rows:
        addr = int(r[addr_i]) + addr_shift
        sym = _extract_symbol(r[name_i])
        val = r[val_i]
        rw = str(r[rw_i]).strip() if rw_i is not None and len(r) > rw_i and r[rw_i] else "R"
        idx_val = r[index_i] if index_i is not None and len(r) > index_i else None

        if val == "unimplemented" or sym == "Pad" or _PLACEHOLDER_NAME.fullmatch(sym):
            continue
        if addr < end or not 0 <= addr <= 65535 or (addr >= base + 2 and rw not in {"R", "RW"}):
            continue

        # Determine kind, unit, sf, and word count
        if type_i is not None and unit_i is not None and sf_i is not None and r[type_i]:
            kind = str(r[type_i]).strip().casefold()
            unit = str(r[unit_i] or "").strip()
            sf = str(r[sf_i] or "").strip()
            if kind == "pad":
                continue
            dtype = _TYPES.get(kind)
            if dtype is None:
                raise ValueError(f"Unsupported type {kind!r} in model {mid} at {addr}")
            words = _STRING_WORDS.get(sym, 8) if dtype == "STRING" else _TYPE_WORDS[dtype]
        else:
            if ref_table is None:
                raise ValueError(f"Missing reference table for model {mid}")
            offset = addr - base
            if idx_val is not None and type(idx_val) is int and idx_val >= 1:
                step = 20 if mid == 160 else (8 if mid in (401, 403) else 0)
                if step:
                    offset -= (idx_val - 1) * step
            if offset not in ref_table:
                continue
            _, words, ref_name, kind, unit, sf = ref_table[offset]
            if ref_name == "Pad" or kind == "pad":
                continue
            dtype = _TYPES[kind]

        address = f"{addr}_{2 * words}" if dtype == "STRING" else str(addr)
        if not Generator.validate_address(address, dtype):
            continue
        if Generator.get_register_count(dtype, address) != words:
            continue
        end = addr + words

        factor = f"{10 ** scales[sf]:.6f}" if sf and sf in scales else "1.000000"
        clean_unit = unit.replace("%", "Pct").replace("Secs", "s")
        label = f"M{mid}_{sym}"
        tag = "" if (mid == 160 and sym in {"DCA", "DCV", "DCW"}) else _TAGS.get(sym, "")
        if idx_val is not None and type(idx_val) is int and idx_val >= 1:
            label += f"_{idx_val}"
            if mid == 160 and sym in _MPPT_TAGS:
                tag = f"{_MPPT_TAGS[sym]}_{idx_val}"
            elif mid in (401, 403) and sym == "InDCA":
                tag = f"I_DC_STRING_{idx_val}"

        if dtype == "U64":
            for half_off, half in ((0, "Hi"), (2, "Lo")):
                regs.append(
                    ModbusRegisterDef(
                        "3",
                        str(addr + half_off),
                        "U32",
                        "",
                        f"{label}_{half}",
                        "",
                        "1.000000",
                        "0.000000",
                        "",
                        "4",
                    )
                )
        else:
            regs.append(
                ModbusRegisterDef(
                    "3", address, dtype, "", label, tag, factor, "0.000000", clean_unit, "4"
                )
            )
    return regs


def _distinct_names(regs: list[ModbusRegisterDef]) -> list[ModbusRegisterDef]:
    seen: set[str] = set()
    seen_tags: set[str] = set()
    out: list[ModbusRegisterDef] = []
    for reg in regs:
        name = reg.name
        if name in seen:
            name = f"{name}_{reg.address.split('_')[0]}"
        seen.add(name)
        tag = reg.tag
        if tag:
            if tag in seen_tags:
                tag = ""
            else:
                seen_tags.add(tag)
        out.append(
            ModbusRegisterDef(
                reg.fc,
                reg.address,
                reg.data_type,
                reg.reserved,
                name,
                tag,
                reg.coef_a,
                reg.coef_b,
                reg.unit,
                reg.action,
            )
        )
    return out


class SunSpecPicsEngine(BaseProductionVendorEngine):
    """Compile SunSpec PICS workbooks across archived official vendor files."""

    MANUFACTURER = "SunSpecPics"
    CLEAN_ROW_CELLS = True

    @classmethod
    def get_model_definitions(
        cls, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        root = repo_root.resolve()
        manifest_path = root / "sources" / "MANIFEST.json"
        if not manifest_path.resolve().is_relative_to(root):
            raise ValueError("Source manifest outside repository")
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        hashes = {doc["relative_path"]: doc["sha256"] for doc in manifest["documents"]}

        ref_path = root / _REF_WORKBOOK
        ref_models = _load_reference_models(ref_path, hashes[_REF_WORKBOOK])

        workbooks: dict[str, openpyxl.Workbook] = {}
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}
        try:
            for spec in PICS_SPECS:
                if spec.source_rel not in workbooks:
                    wb_path = root / spec.source_rel
                    if not wb_path.resolve().is_relative_to(root):
                        raise ValueError(f"Source outside repository: {spec.source_rel}")
                    workbooks[spec.source_rel] = _load_verified_workbook(
                        wb_path, hashes[spec.source_rel]
                    )
                wb = workbooks[spec.source_rel]
                # Detect 1-based PICS addressing from Model 1 ID address (40003 vs 40002).
                ws1 = wb["1"]
                m1_first = next(
                    (
                        r[0]
                        for r in ws1.iter_rows(min_row=2, max_row=10, max_col=2, values_only=True)
                        if type(r[0]) is int
                    ),
                    40002,
                )
                addr_shift = -1 if m1_first == 40003 else 0
                regs: list[ModbusRegisterDef] = []
                for mid in spec.models:
                    regs.extend(
                        _parse_model_sheet(wb[str(mid)], mid, ref_models.get(mid), addr_shift)
                    )
                if not regs:
                    raise ValueError(f"Empty PICS profile: {spec.manufacturer}/{spec.model}")
                key = f"{spec.manufacturer}/{spec.model}"
                models[key] = (spec.category, spec.filename, _distinct_names(regs))
        finally:
            for wb in workbooks.values():
                wb.close()
        return models
