"""
Shared base classes and register model for Apollo-Standard vendor definition engines.

Eliminates duplicated CSV loading, row formatting, bounded source resolution,
and atomic CRLF/UTF-8 file persistence across manufacturer-specific vendor engines.
"""

from __future__ import annotations

import csv
import os
import re
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import ClassVar

from DefFileGenerator.io_utils import find_definition_file, staged_text_output


@dataclass(frozen=True)
class ModbusRegisterDef:
    """Specification of a Modbus register for a Webdyn definition file."""

    fc: str
    address: str
    data_type: str
    reserved: str
    name: str
    tag: str
    coef_a: str
    coef_b: str
    unit: str
    action: str


class BaseVendorDefinitionsEngine:
    """Common register formatting, CSV loading, and atomic persistence primitives."""

    MANUFACTURER: str = ""
    PROTOCOL: str = "Modbus"
    CLEAN_ROW_CELLS: bool = False
    CLEAN_RESERVED_CELL: bool = False
    NETWORK_SHARE_SUBDIR: str = ""
    _NETWORK_SHARE_ROOT: ClassVar[Path] = Path(r"\\WDN-FILES.WEBDYN.COM\Support\Equipementiers")
    _SEARCH_SUBDIRS: ClassVar[tuple[str, ...]] = (
        "tagged_definitions",
        "Definitions",
        "production",
        "Definitions/Classic",
    )
    _IGNORED_WALK_DIRS: ClassVar[frozenset[str]] = frozenset(
        {"sources", ".git", ".venv", ".worktrees"}
    )

    @classmethod
    def clean_cell(cls, val: str) -> str:
        """Sanitize a cell value by removing embedded newlines, semicolons, and extra spaces."""
        s = str(val).replace("\r", " ").replace("\n", " ").replace(";", " - ")
        return re.sub(r"\s+", " ", s).strip()

    @classmethod
    def format_row(cls, index: int, reg: ModbusRegisterDef) -> str:
        """Format a single register definition into an 11-column semicolon row."""
        reserved = cls.clean_cell(reg.reserved) if cls.CLEAN_RESERVED_CELL else reg.reserved
        if cls.CLEAN_ROW_CELLS:
            return (
                f"{index};{reg.fc};{reg.address};{reg.data_type};{reserved};"
                f"{cls.clean_cell(reg.name)};{cls.clean_cell(reg.tag)};"
                f"{cls.clean_cell(reg.coef_a)};{cls.clean_cell(reg.coef_b)};"
                f"{cls.clean_cell(reg.unit)};{cls.clean_cell(reg.action)}"
            )
        return (
            f"{index};{reg.fc};{reg.address};{reg.data_type};{reserved};"
            f"{reg.name};{reg.tag};{reg.coef_a};{reg.coef_b};{reg.unit};{reg.action}"
        )

    @classmethod
    def _write_lines(cls, output_path: Path, lines: Sequence[str]) -> None:
        """Atomically persist CRLF UTF-8 (without BOM) lines to output_path."""
        output_path.parent.mkdir(parents=True, exist_ok=True)
        content = "\r\n".join(lines) + "\r\n"
        with staged_text_output(str(output_path)) as output:
            output.write(content)

    @staticmethod
    def _is_numeric(val: str) -> bool:
        try:
            float(val)
            return True
        except ValueError:
            return False

    @classmethod
    def load_source_csv(cls, source_path: Path) -> list[ModbusRegisterDef]:
        """Load and sanitize registers from an existing verified CSV definition."""
        regs: list[ModbusRegisterDef] = []
        with open(source_path, encoding="utf-8-sig", errors="ignore") as fp:
            reader = csv.reader(fp, delimiter=";")
            next(reader, None)  # Skip header
            for raw_row in reader:
                if not raw_row or not any(raw_row):
                    continue
                row = [cell.replace("\r", " ").replace("\n", " ").strip() for cell in raw_row]
                fc = row[1] if len(row) > 1 and row[1] else "3"
                addr = row[2] if len(row) > 2 and row[2] else "0"
                dtype = row[3] if len(row) > 3 and row[3] else "U16"
                res = row[4] if len(row) > 4 else ""
                name = (row[5] if len(row) > 5 else "").replace(";", " - ")
                tag = row[6] if len(row) > 6 else ""
                raw_coef_a = row[7] if len(row) > 7 and row[7] else "1.000000"
                raw_coef_b = row[8] if len(row) > 8 and row[8] else "0.000000"
                unit = row[9] if len(row) > 9 and row[9] not in ("None", "/", "-") else ""
                action = row[10] if len(row) > 10 and row[10] in ("0", "1", "2", "4", "9") else "4"

                coef_a = raw_coef_a if cls._is_numeric(raw_coef_a) else "1.000000"
                coef_b = raw_coef_b if cls._is_numeric(raw_coef_b) else "0.000000"
                if not fc or fc not in ("1", "2", "3", "4"):
                    fc = "3"

                regs.append(
                    ModbusRegisterDef(
                        fc=fc,
                        address=addr,
                        data_type=dtype,
                        reserved=res,
                        name=name,
                        tag=tag,
                        coef_a=coef_a,
                        coef_b=coef_b,
                        unit=unit,
                        action=action,
                    )
                )
        return regs


class BaseCategoryVendorEngine(BaseVendorDefinitionsEngine):
    """Base vendor engine for manufacturers using (category, model) headers."""

    @classmethod
    def format_header(cls, category: str, model: str) -> str:
        """Format the 11-column header for a Webdyn Modbus definition file."""
        return f"{cls.PROTOCOL};{category};{cls.MANUFACTURER};{model};;;;;;;"

    @classmethod
    def write_definition_file(
        cls,
        output_path: Path,
        category: str,
        model: str,
        registers: Sequence[ModbusRegisterDef],
    ) -> None:
        """Write a definition file strictly adhering to the 5 Webdyn Pillars."""
        lines = [cls.format_header(category, model)]
        for idx, reg in enumerate(registers, 1):
            lines.append(cls.format_row(idx, reg))
        cls._write_lines(output_path, lines)


class BaseProductionVendorEngine(BaseCategoryVendorEngine):
    """Base vendor engine resolving sources from production, consolidated ranges, or share."""

    @classmethod
    def _find_source(cls, repo_root: Path, local_name: str, network_rel_path: str) -> Path | None:
        """Find source CSV either in local production directory or on network share."""
        p_local = find_definition_file(repo_root / "production", local_name)
        if p_local.is_file():
            return p_local
        from DefFileGenerator.range_consolidator import resolve_consolidated_source

        consolidated = resolve_consolidated_source(repo_root, local_name)
        if consolidated is not None:
            return consolidated
        if os.environ.get("ENABLE_NETWORK_SHARE_TESTS") == "1" and cls.NETWORK_SHARE_SUBDIR:
            p_net = cls._NETWORK_SHARE_ROOT / cls.NETWORK_SHARE_SUBDIR / network_rel_path
            if p_net.exists():
                return p_net
        return None


class BaseSearchVendorEngine(BaseCategoryVendorEngine):
    """Base vendor engine resolving sources across standard repo directories and share."""

    CLEAN_ROW_CELLS: bool = True

    @classmethod
    def _find_source(cls, repo_root: Path, filename: str) -> Path | None:
        """Find source CSV file searching across standard project search paths."""
        for sub in cls._SEARCH_SUBDIRS:
            cand = find_definition_file(repo_root / sub, filename)
            if cand.is_file():
                return cand
        if repo_root.is_dir():
            for dirpath, dirs, files in os.walk(repo_root):
                dirs[:] = sorted(d for d in dirs if d not in cls._IGNORED_WALK_DIRS)
                if filename in files:
                    cand = Path(dirpath) / filename
                    if cand.is_file():
                        return cand
        from DefFileGenerator.range_consolidator import resolve_consolidated_source

        consolidated = resolve_consolidated_source(repo_root, filename)
        if consolidated is not None:
            return consolidated
        if os.environ.get("ENABLE_NETWORK_SHARE_TESTS") == "1" and cls.NETWORK_SHARE_SUBDIR:
            net_path = cls._NETWORK_SHARE_ROOT / cls.NETWORK_SHARE_SUBDIR / filename
            if net_path.exists():
                return net_path
        return None


__all__ = [
    "BaseCategoryVendorEngine",
    "BaseProductionVendorEngine",
    "BaseSearchVendorEngine",
    "BaseVendorDefinitionsEngine",
    "ModbusRegisterDef",
]
