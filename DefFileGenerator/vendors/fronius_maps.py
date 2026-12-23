"""Read-only Fronius SunSpec maps from the archived Complete Map worksheets.

Fronius GEN24 Modbus TCP and RTU, Register addresses:
https://manuals.fronius.com/html/4204102649/en-US.html
Use the profile only after checking the actual model chain. The published register
numbers start at one. Webdyn needs the corresponding zero-based Modbus addresses.
Dynamic values use the signed exponent of the same model: raw * 10**SF.
"""

from __future__ import annotations

import hashlib
import io
import json
from dataclasses import dataclass
from pathlib import Path

import openpyxl

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.extractor import _check_excel_archive, _read_excel_data
from DefFileGenerator.vendors._base import BaseProductionVendorEngine, ModbusRegisterDef

# File prefix, tracker count and availability of the separate storage workbook.
_MAPS = (
    ("Gen24_Primo_Symo", 2, True),
    ("Tauro_ECO", 1, False),
    ("Tauro", 3, False),
    ("Verto", 3, True),
    ("Verto", 4, True),
)
_TYPES = {
    "uint16": "U16",
    "count": "U16",
    "enum16": "U16",
    "bitfield16": "U16",
    "int16": "I16",
    "sunssf": "I16",
    "float32": "F32",
    "uint32": "U32",
    "bitfield32": "U32",
    "acc32": "U32",
    "string": "STRING",
    "string16": "STRING",
    "string32": "STRING",
    "acc64": "U64",
    "uint64": "U64",
}
_TAGS = {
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
    "PF": "PF",
    "Hz": "FREQ",
    "WH": "E_TOT",
    "DCA": "I_DC",
    "DCV": "U_DC",
    "DCW": "P_DC",
    "TmpCab": "TEMP_INT",
    "St": "STATE",
    "WRtg": "P_RATED",
    "Ris": "R_ISO",
    "ChaState": "SOC",
}
_MPPT_TAGS = {"DCA": "I_DC", "DCV": "U_DC", "DCW": "P_DC"}
_STORAGE_RATINGS = {"WHRtg", "MaxChaRte", "MaxDisChaRte"}


@dataclass(frozen=True)
class _Point:
    block: str
    address: int
    words: int
    name: str
    kind: str
    unit: str
    scale: str
    value: str


def _read_map(path: Path, digest: str) -> list[_Point]:
    """Read absolute addresses only. The other sheets repeat offsets starting at 1."""
    data = _read_excel_data(str(path))
    if hashlib.sha256(data).hexdigest() != digest:
        raise ValueError(f"Unverified Fronius source: {path.name}")
    _check_excel_archive(data)
    book = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    points: list[_Point] = []
    try:
        table = book["Complete Map"]
        if table.max_column not in (11, 13) or not 1 <= table.max_row <= 512:
            raise ValueError(f"Unexpected map size: {path.name}")
        expected = 40001
        next_id = 40003
        block = "SunS"
        for row in table.iter_rows(max_row=512, max_col=11, values_only=True):
            start, end, size, access, functions, name, _, kind, unit, sf, value = row
            if start in (None, "Start") or (
                not points
                and (str(start).startswith("Fronius ") or str(start).startswith("Smart Meter "))
            ):
                continue
            if (
                any(type(n) is not int for n in (start, end, size))
                or start != expected
                or not 1 <= size <= 16
                or end != start + size - 1
                or access not in ("R", "RW")
                or "0x03" not in str(functions).split()
                or not isinstance(name, str)
                or not name
            ):
                raise ValueError(f"Invalid register {expected} in {path.name}")
            if not points and (name != "SID" or "SunS" not in str(value)):
                raise ValueError(f"Missing SunSpec identifier: {path.name}")
            if name == "ID":
                if start != next_id:
                    raise ValueError(f"Invalid SunSpec chain at {start}")
                block = str(value)
            if name == "L":
                if start != next_id + 1 or points[-1].name != "ID":
                    raise ValueError(f"Malformed model at {start}")
                next_id = start + 1 + int(str(value).split()[0], 0)
            expected = end + 1
            if kind == "pad" or str(value).startswith("not supported"):
                continue
            points.append(
                _Point(
                    block,
                    start - 1,
                    size,
                    name,
                    kind.casefold() if isinstance(kind, str) else kind,
                    unit or "",
                    str(sf) if sf is not None else "",
                    str(value) if value is not None else "",
                )
            )
    finally:
        book.close()
    if block != "0xFFFF" or next_id != expected:
        raise ValueError(f"Incomplete SunSpec chain: {path.name}")
    return points


def _coefficient(value: str) -> str:
    if not value or value.startswith("auto-scaled"):
        return "1.000000"
    if value not in {"-3", "-2", "-1", "0", "1", "2"}:
        raise ValueError(f"Unexpected Fronius scale factor: {value!r}")
    return f"{10 ** int(value):.6f}"


def _registers(
    points: list[_Point], trackers: int, *, single_phase: bool = False
) -> list[ModbusRegisterDef]:
    scales = {(p.block, p.name): _coefficient(p.value) for p in points if p.kind == "sunssf"}
    result: list[ModbusRegisterDef] = []
    for p in points:
        if single_phase and "depending on the grid connection" in p.value:
            continue
        block = p.block.split(", ")[0 if single_phase else -1]
        tag = _TAGS.get(p.name, "")
        label = f"M{block}_{p.name}" if block != "SunS" else "SunS"
        if p.name.startswith("module/"):
            _, number, field = p.name.split("/")
            if int(number) <= trackers:
                label = f"M160_MPPT{number}_{field}"
                if field in _MPPT_TAGS:
                    tag = f"{_MPPT_TAGS[field]}_MPPT_{number}"
            else:
                port = "Charge" if int(number) == trackers + 1 else "Discharge"
                label = f"M160_{port}_{field}"
        address = f"{p.address}_{2 * p.words}" if p.kind == "string" else str(p.address)
        dtype = _TYPES[p.kind]
        if Generator.get_register_count(dtype, address) != p.words:
            raise ValueError(f"Type/width mismatch for {label}")
        factor = scales[p.block, p.scale] if p.scale else "1.000000"
        unit = p.unit.strip().replace("%", "Pct").replace("Secs", "s")
        # Classic lacks a native acc64. Reassemble as Hi * 2**32 + Lo (Wh).
        if dtype == "U64":
            for offset, half in ((0, "Hi"), (2, "Lo")):
                result.append(
                    ModbusRegisterDef(
                        "3",
                        str(p.address + offset),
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
            result.append(
                ModbusRegisterDef(
                    "3", address, dtype, "", label, tag, factor, "0.000000", unit, "4"
                )
            )
    return result


def _storage_point(p: _Point, trackers: int) -> bool:
    if p.block == "120":
        return p.name.removesuffix("_SF") in _STORAGE_RATINGS
    if p.block == "160":
        if p.name.startswith("module/"):
            return int(p.name.split("/")[1]) > trackers
        return p.kind == "sunssf" or p.name in {"ID", "L", "N"}
    return p.block == "124"


def _append_reg(
    result: list[ModbusRegisterDef],
    address_int: int,
    words: int,
    kind: str,
    label: str,
    tag: str,
    factor: str,
    unit: str,
) -> None:
    address = f"{address_int}_{2 * words}" if kind.startswith("string") else str(address_int)
    dtype = _TYPES[kind]
    if Generator.get_register_count(dtype, address) != words:
        raise ValueError(f"Type/width mismatch for {label}")
    clean_unit = unit.strip().replace("%", "Pct").replace("Secs", "s")
    # Classic lacks a native 64-bit counter. Reassemble as Hi * 2**32 + Lo.
    if dtype == "U64":
        for offset, half in ((0, "Hi"), (2, "Lo")):
            result.append(
                ModbusRegisterDef(
                    "3",
                    str(address_int + offset),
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
        result.append(
            ModbusRegisterDef(
                "3", address, dtype, "", label, tag, factor, "0.000000", clean_unit, "4"
            )
        )


def _argeno_registers(
    path: Path, digest: str, sheet_ids: tuple[str, ...]
) -> list[ModbusRegisterDef]:
    data = _read_excel_data(str(path))
    if hashlib.sha256(data).hexdigest() != digest:
        raise ValueError(f"Unverified Fronius source: {path.name}")
    _check_excel_archive(data)
    book = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    result: list[ModbusRegisterDef] = []
    try:
        for sid in sheet_ids:
            table = book[sid]
            block_num = 0
            in_repeat = False
            for row in table.iter_rows(min_row=2, max_row=256, max_col=9, values_only=True):
                start, name, _, kind, size, _, unit, _, _ = row
                if start is None or name is None or kind == "pad":
                    continue
                if type(start) is not int or type(size) is not int or not 1 <= size <= 32:
                    raise ValueError(f"Invalid Argeno row {start} in sheet {sid}")
                kind_key = str(kind).casefold()
                if sid in {"160", "714"} and name == "ID" and int(start) > 41031:
                    if sid == "160" and int(start) > 41031:
                        in_repeat = True
                        block_num += 1
                    elif sid == "714" and int(start) > 42068:
                        in_repeat = True
                        block_num += 1
                if in_repeat:
                    prefix = f"MPPT{block_num}" if sid == "160" else f"Port{block_num}"
                    label = f"M{sid}_{prefix}_{name}"
                    tag = (
                        f"{_MPPT_TAGS[name]}_MPPT_{block_num}"
                        if sid == "160" and name in _MPPT_TAGS
                        else ""
                    )
                else:
                    label = f"M{sid}_{name}"
                    tag = _TAGS.get(name, "")
                _append_reg(
                    result,
                    start - 1,
                    size,
                    kind_key,
                    label,
                    tag,
                    "1.000000",
                    str(unit or ""),
                )
    finally:
        book.close()
    return result


def _accessory_models(
    source: Path, hashes: dict[str, str]
) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
    models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}
    # 1. Smart Meter Float (1-phase vs 3-phase)
    meter_fn = "Smart_Meter_Register_Map_Float.xlsx"
    meter_pts = _read_map(source / "Fronius" / meter_fn, hashes[f"sources/Fronius/{meter_fn}"])
    for model, single in (("Smart_Meter_1Ph_Float", True), ("Smart_Meter_3Ph_Float", False)):
        regs: list[ModbusRegisterDef] = []
        for p in meter_pts:
            if p.block == "0xFFFF":
                continue
            if (
                single
                and "not-supported" in p.value
                and (
                    "PhB" in p.name
                    or "PhC" in p.name
                    or "phB" in p.name
                    or "phC" in p.name
                    or "PPV" in p.name
                )
            ):
                continue
            block = "1" if p.block == "1" else ("211" if single else "213")
            label = "SunS" if block == "SunS" else f"M{block}_{p.name}"
            _append_reg(
                regs, p.address, p.words, p.kind, label, _TAGS.get(p.name, ""), "1.000000", p.unit
            )
        models[model] = ("Meter", f"MET_Fronius_{model}.csv", regs)

    # 2. IG Sensor Card (1, 302, 303, 307)
    sensor_fn = "IG_Sensor_Card_Register_Map_Float_and_Int&SF_v1.0.xlsx"
    sensor_pts = _read_map(source / "Fronius" / sensor_fn, hashes[f"sources/Fronius/{sensor_fn}"])
    sensor_tags = {
        "GHI": "GHI",
        "TmpBOM": "TEMP_MOD",
        "TmpAmb": "TEMP_AMB",
        "WndSpd": "WIND_SPEED",
    }
    sensor_regs: list[ModbusRegisterDef] = []
    for p in sensor_pts:
        if p.block == "0xFFFF":
            continue
        label = "SunS" if p.block == "SunS" else f"M{p.block}_{p.name}"
        factor = (
            _coefficient(p.scale) if p.scale in {"-3", "-2", "-1", "0", "1", "2"} else "1.000000"
        )
        tag = sensor_tags.get(p.name, _TAGS.get(p.name, ""))
        _append_reg(sensor_regs, p.address, p.words, p.kind, label, tag, factor, p.unit)
    models["IG_Sensor_Card_SunSpec"] = (
        "Sensor",
        "SEN_Fronius_IG_Sensor_Card_SunSpec.csv",
        sensor_regs,
    )

    # 3. IG String Control (1, 403)
    str_fn = "IG_String_Control_Register_Map_Float_and_Int&SF_v1.0.xlsx"
    str_pts = _read_map(source / "Fronius" / str_fn, hashes[f"sources/Fronius/{str_fn}"])
    str_regs: list[ModbusRegisterDef] = []
    input_idx = 0
    for p in str_pts:
        if p.block == "0xFFFF":
            continue
        if p.block == "403" and p.name == "InID":
            input_idx += 1
        if input_idx > 0 and p.block == "403":
            label = f"M403_{p.name}_{input_idx}"
            factor = "0.001000" if p.name in {"InDCA", "InDCAhr"} else "1.000000"
        else:
            label = "SunS" if p.block == "SunS" else f"M{p.block}_{p.name}"
            factor = (
                "0.010000" if p.name == "DCA" else ("0.001000" if p.name == "DCAhr" else "1.000000")
            )
        _append_reg(
            str_regs, p.address, p.words, p.kind, label, _TAGS.get(p.name, ""), factor, p.unit
        )
    models["IG_String_Control_SunSpec"] = (
        "Other",
        "OTH_Fronius_IG_String_Control_SunSpec.csv",
        str_regs,
    )

    # 4. Argeno Register Map (IntSF, Float, Controls, DER_700)
    argeno_fn = "Argeno_Register_Map.xlsx"
    argeno_path = source / "Fronius" / argeno_fn
    argeno_digest = hashes[f"sources/Fronius/{argeno_fn}"]
    for model, sheets in (
        ("Argeno_SunSpec_IntSF", ("1", "103", "120", "121", "122", "160")),
        ("Argeno_SunSpec_Float", ("1", "113", "120", "121", "122", "160")),
        ("Argeno_Controls", ("123", "145")),
        ("Argeno_DER_700", ("701", "702", "714")),
    ):
        models[model] = (
            "Inverter",
            f"INV_Fronius_{model}.csv",
            _argeno_registers(argeno_path, argeno_digest, sheets),
        )
    return models


class FroniusMapEngine(BaseProductionVendorEngine):
    """Compile the documented inverter, storage and control readback profiles."""

    MANUFACTURER = "Fronius"
    CLEAN_ROW_CELLS = True

    @classmethod
    def get_model_definitions(
        cls, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        root = repo_root.resolve()
        source = root / "sources"
        index = source / "MANIFEST.json"
        if not index.resolve().is_relative_to(root):
            raise ValueError("Source manifest outside repository")
        manifest = json.loads(index.read_text(encoding="utf-8"))
        hashes = {doc["relative_path"]: doc["sha256"] for doc in manifest["documents"]}
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}

        def add(model: str, regs: list[ModbusRegisterDef]) -> None:
            # Shared profiles are emitted once, only if every applicable source agrees.
            if not regs or (model in models and models[model][2] != regs):
                raise ValueError(f"Inconsistent Fronius profile: {model}")
            models[model] = ("Inverter", f"INV_Fronius_{model}.csv", regs)

        for family, trackers, storage in _MAPS:
            suffix = f"_{trackers}MPPT" if family == "Verto" else ""
            for fmt in ("Float", "Int&SF"):
                mode = fmt.replace("&", "")
                for variant in ("", "_storage") if storage else ("",):
                    filename = f"{family}_Inverter_Register_Map{suffix}_{fmt}{variant}.xlsx"
                    path = source / cls.MANUFACTURER / filename
                    if not path.resolve().is_relative_to(root):
                        raise ValueError(f"Source outside repository: {filename}")
                    points = _read_map(path, hashes[f"sources/Fronius/{filename}"])
                    inverter_id = "113" if mode == "Float" else "103"
                    if family == "Gen24_Primo_Symo":
                        inverter_id = "111, 113" if mode == "Float" else "101, 103"
                    chain = ["1", inverter_id, "120", "121", "122", "123", "160"]
                    ports = [f"'MPPT {n}'" for n in range(1, trackers + 1)]
                    if variant:
                        chain.append("124")
                        ports.extend([f"'StCha {trackers + 1}'", f"'StDisCha {trackers + 2}'"])
                    if [p.block for p in points if p.name == "ID"] != [*chain, "0xFFFF"] or [
                        p.value for p in points if p.name.endswith("/IDStr")
                    ] != ports:
                        raise ValueError(f"Unexpected Fronius models or ports: {filename}")
                    controls = [p for p in points if p.block == "123"]
                    add(f"SunSpec_Controls_{mode}", _registers(controls, trackers))
                    if variant:
                        battery = [p for p in points if _storage_point(p, trackers)]
                        add(f"{family}{suffix}_Storage_{mode}", _registers(battery, trackers))
                        continue
                    core = [p for p in points if p.block not in {"123", "0xFFFF"}]
                    if family == "Gen24_Primo_Symo":
                        add(f"Gen24_Primo_{mode}", _registers(core, trackers, single_phase=True))
                        model = "Gen24_Symo"
                    elif trackers == 3:
                        model = "Tauro_Verto_3MPPT"
                    else:
                        model = f"{family}{suffix}"
                    add(f"{model}_{mode}", _registers(core, trackers))
        for model, entry in _accessory_models(source, hashes).items():
            if not entry[2] or model in models:
                raise ValueError(f"Inconsistent Fronius profile: {model}")
            models[model] = entry
        return models
