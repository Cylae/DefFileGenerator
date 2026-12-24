"""Victron GX service maps and direct EV Charging Station telemetry.

GX Modbus-TCP manual sections 2, 3 and 5. One service per Unit ID, FC04 at
the listed address, engineering value = raw / Scalefactor. The legacy 2.x
combined catalogs remain available for lookup, not for polling one Unit ID.
"""

from __future__ import annotations

import hashlib
import io
import re
from collections import Counter, defaultdict
from collections.abc import Iterator
from dataclasses import replace
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.extractor import _check_excel_archive
from DefFileGenerator.vendors._base import BaseProductionVendorEngine, ModbusRegisterDef

_GX = {
    "2.07": "42fd5cab2291c0198880a98433e972b09c985655db5a339b6cfbcc88231fea35",
    "2.23": "44ea87e36a237e046a7073af41b1402906bf2236ced415416c287de87c058827",
    "2.80": "3ab649efbe1866debaee70214a9d122e8db9b9f2f70104efd8dea283754ad490",
    "3.81": "5a81fbf8226bd1f35cfa681a438322766633f958d5a55a65a60ee2eff888110d",
}
_EVCS = "7ec6fd16d65438d62d00d832cabbb5c15b7ef3416d6a6106d4bd6ee004f190f2"
_EVCS_FILE = "EVCS-Modbus-TCP-register-list-v3.9.xlsx"
_TYPES = {"uint16": "U16", "int16": "I16", "uint32": "U32", "int32": "I32", "uint64": "U64"}
_CATEGORIES = {
    "INV": ("Inverter", {"vebus", "inverter", "pvinverter", "multi"}),
    "BAT": ("Battery", {"battery"}),
    "SEN": ("Sensor", {"tank", "temperature", "meteo", "gps", "digitalinput"}),
    "MET": ("Meter", {"acload", "grid", "pulsemeter"}),
    "COM": ("Logger", {"system", "platform", "settings", "hub4"}),
}
# Only unambiguous single-instance quantities. No measurement is promoted to a command.
_TAGS = {
    3: "U_AC_1",
    4: "U_AC_2",
    5: "U_AC_3",
    6: "I_AC_1",
    7: "I_AC_2",
    8: "I_AC_3",
    9: "FREQ",
    840: "U_DC",
    841: "I_DC",
    842: "P_DC",
    843: "SOC",
}
_Model = tuple[str, str, list[ModbusRegisterDef]]


def _workbook_rows(path: Path, expected: str, sheet: str) -> list[tuple[Any, ...]]:
    """Read only the reviewed bytes. Some Field list sheets declare 1,048,576 rows."""
    with path.open("rb") as stream:
        raw = stream.read(1024 * 1024)
        if stream.read(1) or hashlib.sha256(raw).hexdigest() != expected:
            raise ValueError(f"Unreviewed Victron register list: {path.name}")
    _check_excel_archive(raw)
    workbook = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    try:
        return list(
            workbook[sheet].iter_rows(min_row=3, max_row=2048, max_col=10, values_only=True)
        )
    finally:
        workbook.close()


def _registers(rows: list[tuple[Any, ...]]) -> list[ModbusRegisterDef]:
    # Reject both meanings of a repeated address instead of picking the first
    # (2.80 solar tracker 3725 and AC load serial/power 3902).
    counts = Counter(row[2] for row in rows)
    registers: list[ModbusRegisterDef] = []
    occupied: set[int] = set()
    for _, label, addr, kind, scale, _, path, writable, unit, remarks in rows:
        if label == "RESERVED" or counts[addr] != 1 or writable not in ("yes", "no"):
            continue
        # 3.81 labels 5209 as oil temperature but gives a runtime path and seconds.
        if "deprecated" in str(remarks).casefold() or addr == 5209:
            continue
        if type(addr) is not int or not (label or path):
            raise ValueError(f"Invalid GX measurement at {addr}")
        address = str(addr)
        string = re.fullmatch(r"string\[(\d+)\]", str(kind), re.I)
        if string:
            # Workbook length counts 16-bit registers. SunPM takes bytes.
            address += f"_{2 * int(string[1])}"
            dtype, factor = "STRING", "1"
        elif kind in _TYPES:
            dtype = _TYPES[kind]
            divisor = Decimal(str(scale))
            if not divisor.is_finite() or not divisor:
                raise ValueError(f"Invalid GX scale at {addr}")
            factor = format(Decimal(1) / divisor, "f")
        elif kind in ("in16", "unit32"):
            continue  # Unconfirmed types at 3911/3913/3915 and 3310.
        else:
            raise ValueError(f"Unknown GX type at {addr}: {kind}")
        words = range(addr, addr + Generator.get_register_count(dtype, address))
        if not Generator.validate_address(address, dtype) or occupied.intersection(words):
            raise ValueError(f"Overlapping or invalid GX range at {addr}")
        occupied.update(words)
        # Column I also carries state enumerations, references and prose.
        unit = str(unit or "").strip()
        if any(c in unit for c in ("=", ";", ":", "\n")) or len(unit) > 16:
            unit = ""
        name = VictronEngine.clean_cell(label or path)
        if dtype == "U64":
            # Classic has no native 64-bit time. Read adjacent halves in one request.
            if addr != 830 or factor != "1":
                raise ValueError(f"Unreviewed GX 64-bit value at {addr}")
            for offset, half in ((0, "Hi"), (2, "Lo")):
                registers.append(
                    ModbusRegisterDef(
                        "4", str(addr + offset), "U32", "", f"{name}_{half}", "", "1", "0", "", "4"
                    )
                )
        else:
            registers.append(
                ModbusRegisterDef(
                    "4", address, dtype, "", name, _TAGS.get(addr, ""), factor, "0", unit, "4"
                )
            )
    return sorted(registers, key=_address)


def _address(reg: ModbusRegisterDef) -> int:
    return int(reg.address.partition("_")[0])


def _distinct_names(registers: list[ModbusRegisterDef]) -> list[ModbusRegisterDef]:
    counts = Counter(r.name.casefold() for r in registers)
    return [
        replace(r, name=f"{r.name} ({_address(r)})") if counts[r.name.casefold()] > 1 else r
        for r in registers
    ]


def _evcs_models(folder: Path) -> Iterator[tuple[str, _Model]]:
    """Only R rows on the station's direct Unit 1 FC03 interface, table v3.9."""
    rows = _workbook_rows(folder / _EVCS_FILE, _EVCS, "Holding registers")
    for hardware in ("V1", "V2"):
        registers: list[ModbusRegisterDef] = []
        for address, name, kind, _, _, access, _, notes, *_ in rows:
            if access != "R" or (hardware == "V1" and "v2 only" in str(notes)):
                continue
            if address == "5001 - 5006":
                addr, dtype = "5001_12", "STRING"
            else:
                addr, dtype = str(int(address)), _TYPES[kind]
            if addr in ("5020", "5024", "5112"):
                continue
            if addr in ("5019", "5023", "5111"):
                # Adjacent H then L words. Error and warning masks are L then H
                # and are deliberately kept as separate words.
                dtype, name = "U32", name.removesuffix(" H")
            unit, factor = "", "1"
            match = re.match(r"^(kWh|currency|%|°C|V|A)\*(100|10)\b", str(notes))
            if match:
                unit, factor = match[1], "0.01" if match[2] == "100" else "0.1"
            elif notes in ("W", "s") or addr == "5111":
                unit = "s" if addr == "5111" else str(notes)
            tag = {"5001_12": "SERIAL", "5014": "P_AC", "5023": "E_TOT"}.get(addr, "")
            registers.append(
                ModbusRegisterDef("3", addr, dtype, "", name, tag, factor, "0", unit, "4")
            )
        model = f"EVCS_{hardware}_3.9"
        yield model, ("Other", f"OTH_Victron_{model}.csv", registers)


class VictronEngine(BaseProductionVendorEngine):
    """Build read-only profiles from the pinned manufacturer's spreadsheets."""

    MANUFACTURER = "Victron"

    @staticmethod
    def sources_for(model: str) -> list[str]:
        if model.startswith("EVCS_"):
            return [_EVCS_FILE]
        return [f"CCGX-Modbus-TCP-register-list-{rev}.xlsx" for rev in _GX if rev in model]

    @classmethod
    def get_model_definitions(cls, repo_root: Path) -> dict[str, _Model]:
        folder = repo_root / "sources" / cls.MANUFACTURER
        if not folder.resolve().is_relative_to(repo_root.resolve()):
            raise ValueError("Victron source folder outside repository")
        for filename in [_EVCS_FILE, *(f"CCGX-Modbus-TCP-register-list-{rev}.xlsx" for rev in _GX)]:
            if (folder / filename).resolve().parent != folder.resolve():
                raise ValueError(f"Invalid Victron source path: {filename}")
        models = dict(_evcs_models(folder))
        profiles: dict[tuple[str, tuple[tuple[str, str, str, str], ...]], list[str]] = defaultdict(
            list
        )
        latest: dict[
            tuple[str, tuple[tuple[str, str, str, str], ...]], list[ModbusRegisterDef]
        ] = {}
        for rev, digest in _GX.items():
            stem = f"CCGX-Modbus-TCP-register-list-{rev}"
            rows = _workbook_rows(folder / f"{stem}.xlsx", digest, "Field list")
            services: dict[str, list[tuple[Any, ...]]] = defaultdict(list)
            for row in rows:
                if row[0]:
                    service = str(row[0]).removeprefix("com.victronenergy.")
                    if not re.fullmatch("[a-z0-9]+", service):
                        raise ValueError(f"Invalid GX service: {service}")
                    services[service].append(row)
            aggregate: list[ModbusRegisterDef] = []
            for service, entries in sorted(services.items()):
                regs = _registers(entries)
                if not regs:
                    raise ValueError(f"Empty GX profile: {service}")
                aggregate.extend(regs)
                layout = tuple((r.address, r.data_type, r.coef_a, r.unit) for r in regs)
                key = service, layout
                profiles[key].append(rev)
                latest[key] = regs
            if rev.startswith("2."):
                models[stem] = (
                    "Other",
                    f"OTH_Victron_{stem}_Generic.csv",
                    _distinct_names(sorted(aggregate, key=_address)),
                )
        for key, revisions in profiles.items():
            service = key[0]
            prefix, category = next(
                ((p, c) for p, (c, services_set) in _CATEGORIES.items() if service in services_set),
                ("OTH", "Other"),
            )
            model = f"GX_{service}_{'_'.join(revisions)}"
            models[model] = (
                category,
                f"{prefix}_Victron_{model}.csv",
                _distinct_names(latest[key]),
            )
        return models
