"""Delta PICS profiles for SunSpec read holding registers (FC03).

The Delta v1.23 model table supplies widths, types, units, and SF references.
Each device PICS gives absolute PDU addresses, support, and scale exponents.
Keep the complete model chain for address checks even when only selecting a
subset of models. Control readbacks never authorize writes.
"""

from __future__ import annotations

import hashlib
import io
import json
from pathlib import Path
from typing import Any

import openpyxl

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.extractor import _check_excel_archive, _read_excel_data
from DefFileGenerator.sunspec.generator import TYPE_MAPPING
from DefFileGenerator.vendors._base import BaseProductionVendorEngine, ModbusRegisterDef

_TABLE = "Delta-Sunspec protocol_v1.23_20220906.xlsx"
# The file stem is a source identifier. For example, the M15A COM115 PICS
# reports version 01.16. Never infer the running firmware from a file name.
# Values are the shared core, model 401 string and model 123 readback profiles.
_PICS = {
    "M15A-flex_COM115.xlsx": ("M15A_M30A_Flex", "M15A_Flex", "M_Series"),
    "M30A-flex_COM117.xlsx": ("M15A_M30A_Flex", "M30A_Flex", "M_Series"),
    "M30A_COM147.xlsx": ("RPI_M30A", "", "M_Series"),
    "M50A-flex_COM114.xlsx": ("M50A_Flex", "M50A_Flex", "M_Series"),
    "M50A_COM139.xlsx": ("RPI_M50A", "", "RPI_M50A"),
    "M70A_COM01.20.xlsx": ("M70A", "M70A", "M_Series"),
    "M70AFLEX_COM01.28.xlsx": ("M70A_Flex", "M70A", "M_Series"),
    "M100A_280_COM1.15.xlsx": ("M100A_280", "M100A_280", "M_Series"),
}
_GROUPS = {"SunSpec": (1, 103, 120, 121, 122, 160), "Strings": (401,), "Controls": (123,)}
PROFILE_SOURCES: dict[str, tuple[str, ...]] = {}
for _filename, _models in _PICS.items():
    for _group, _family in zip(_GROUPS, _models, strict=True):
        if _family:
            _key = f"{_family}_{_group}"
            PROFILE_SOURCES[_key] = (*PROFILE_SOURCES.get(_key, (_TABLE,)), _filename)

_TAGS = {
    "Mn": "MANUFACTURER",
    "Md": "MODEL",
    "SN": "SERIAL",
    "DA": "UNIT_ID",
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
}
_MPPT = {"DCA": "I_DC_MPPT", "DCV": "U_DC_MPPT", "DCW": "P_DC_MPPT"}
_TYPES = {**TYPE_MAPPING, "count": "U16", "acc32": "U32"}
_Row = tuple[Any, ...]
_Sheets = dict[int, list[_Row]]


def _read_sheets(path: Path, digest: str, *, reference: bool = False) -> _Sheets:
    data = _read_excel_data(str(path))
    if hashlib.sha256(data).hexdigest() != digest:
        raise ValueError(f"Unverified Delta source: {path.name}")
    _check_excel_archive(data)
    book = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        selected = {mid for group in _GROUPS.values() for mid in group}
        result: _Sheets = {}
        next_id = 40002
        for sheet in book:
            if not sheet.title.isdecimal():
                continue
            mid = int(sheet.title)
            if reference and mid not in selected:
                continue
            if not 3 <= sheet.max_row <= 512 or not 7 <= sheet.max_column <= 20:
                raise ValueError(f"Invalid sheet dimensions: {path.name}, {mid}")
            rows = [
                r
                for r in sheet.iter_rows(
                    min_row=2,
                    max_row=sheet.max_row,
                    max_col=11 if reference else 7,
                    values_only=True,
                )
                if r[0] is not None
            ]
            if not reference:
                if (
                    len(rows) < 2
                    or rows[0][:2] != (next_id, "ID")
                    or rows[1][:2] != (next_id + 1, "L")
                    or rows[0][4] != mid
                    or type(rows[1][4]) is not int
                    or not 0 < rows[1][4] <= 65534 - next_id
                ):
                    raise ValueError(f"Broken Delta chain: {path.name}, {mid}")
                next_id += 2 + rows[1][4]
            if mid in selected:
                result[mid] = rows
        return result
    finally:
        book.close()


def _registers(mid: int, rows: list[_Row], reference: list[_Row]) -> list[ModbusRegisterDef]:
    """Cross-check absolute addresses and repeat indices against the model table."""
    base, length = rows[0][0], rows[1][4]
    schema = {r[0]: r for r in reference if type(r[0]) is int}
    scales: dict[str, int] = {}
    for addr, point, _, _, value, _, _ in rows:
        symbol = point.rsplit("(", 1)[-1].rstrip(")")
        if symbol.endswith("_SF") and value != "unimplemented":
            if type(value) is not int or not -6 <= value <= 6:
                raise ValueError(f"Invalid scale at {addr}")
            scales[symbol] = value
    regs: list[ModbusRegisterDef] = []
    end = base
    for addr, point, index, _, value, rw, _ in rows:
        if value == "unimplemented" or point == "Pad":
            continue
        if type(addr) is not int or addr < end or (addr >= base + 2 and rw not in {"R", "RW"}):
            raise ValueError(f"Invalid Delta point at {addr}")
        offset = addr - base
        if index is not None:
            if mid not in (160, 401) or type(index) is not int or not 1 <= index <= 64:
                raise ValueError(f"Invalid Delta repeat at {addr}")
            offset -= (index - 1) * (20 if mid == 160 else 8)
        row = schema[offset]
        words, name, kind, unit, sf = row[2], row[3], row[7], row[8] or "", row[9]
        if point.rsplit("(", 1)[-1].rstrip(")") != name or addr + words > base + length + 2:
            raise ValueError(f"Delta model mismatch at {addr}")
        if (
            addr >= base + 2
            and mid != 1
            and not name.endswith("_SF")
            and value != "supported"
            and type(value) is not int
        ):
            raise ValueError(f"Ambiguous support at {addr}")
        end = addr + words
        # The PICS give a fixed zero exponent for the two temperatures.
        # The general table marks the exponent register itself unsupported.
        if name == "Tmp_SF":
            continue
        dtype = _TYPES[kind]
        address = f"{addr}_{2 * words}" if dtype == "STRING" else str(addr)
        if Generator.get_register_count(dtype, address) != words:
            raise ValueError(f"Invalid width at {addr}")
        factor = 10 ** scales[sf] if sf else 1
        label = f"M{mid}_{name}"
        tag = _TAGS.get(name, "")
        if index is not None:
            label += f"_{index}"
            if mid == 160 and name in _MPPT:
                tag = f"{_MPPT[name]}_{index}"
            elif mid == 401 and name == "InDCA":
                tag = f"I_DC_STRING_{index}"
        regs.append(
            ModbusRegisterDef(
                "3",
                address,
                dtype,
                "",
                label,
                tag,
                f"{factor:.6f}",
                "0.000000",
                unit.replace("%", "Pct").replace("Secs", "s"),
                "4",
            )
        )
    return regs


class DeltaMapEngine(BaseProductionVendorEngine):
    """Emit one definition per distinct implementation and functional group."""

    MANUFACTURER = "Delta"
    CLEAN_ROW_CELLS = True

    @classmethod
    def get_model_definitions(
        cls, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        root = repo_root.resolve()
        index = root / "sources/MANIFEST.json"
        if not index.resolve().is_relative_to(root):
            raise ValueError("Source manifest outside repository")
        manifest = json.loads(index.read_text(encoding="utf-8"))
        hashes = {doc["relative_path"]: doc["sha256"] for doc in manifest["documents"]}

        def read(name: str) -> _Sheets:
            rel = f"sources/Delta/{name}"
            if not (root / rel).resolve().is_relative_to(root):
                raise ValueError(f"Source outside repository: {name}")
            return _read_sheets(root / rel, hashes[rel], reference=name == _TABLE)

        reference = read(_TABLE)
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}
        for file, families in _PICS.items():
            sheets = read(file)
            for (group, ids), family in zip(_GROUPS.items(), families, strict=True):
                if not family:
                    continue
                model = f"{family}_{group}"
                regs = [reg for mid in ids for reg in _registers(mid, sheets[mid], reference[mid])]
                if not regs or (model in models and models[model][2] != regs):
                    raise ValueError(f"Inconsistent Delta profile: {model}")
                models[model] = ("Inverter", f"INV_Delta_{model}.csv", regs)
        return models
