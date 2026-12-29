"""
Shared base classes and register model for Apollo-Standard vendor definition engines.

Eliminates duplicated CSV loading, row formatting, bounded source resolution,
and atomic CRLF/UTF-8 file persistence across manufacturer-specific vendor engines.
"""

from __future__ import annotations

import csv
import io
import logging
import math
import os
import re
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import ClassVar

from DefFileGenerator.def_gen import ALLOWED_ACTIONS, Generator
from DefFileGenerator.io_utils import (
    DefinitionIndex,
    atomic_copy_file,
    decode_definition_bytes,
    find_definition_file,
    staged_text_output,
)

logger = logging.getLogger(__name__)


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
    VALID_ACTION_CODES: ClassVar[frozenset[str]] = ALLOWED_ACTIONS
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
        s = re.sub(r"\s+", " ", s).strip()
        return Generator.sanitize_csv_field(s)

    @classmethod
    def format_row(cls, index: int, reg: ModbusRegisterDef) -> str:
        """Format a single register definition into an 11-column semicolon row."""
        reserved = cls.clean_cell(reg.reserved) if cls.CLEAN_RESERVED_CELL else reg.reserved
        if cls.CLEAN_ROW_CELLS:
            fields = [
                str(index),
                reg.fc,
                reg.address,
                reg.data_type,
                reserved,
                cls.clean_cell(reg.name),
                cls.clean_cell(reg.tag),
                cls.clean_cell(reg.coef_a),
                cls.clean_cell(reg.coef_b),
                Generator.sanitize_unit(reg.unit.replace(";", " - ").strip()),
                cls.clean_cell(reg.action),
            ]
        else:
            fields = [
                str(index),
                reg.fc,
                reg.address,
                reg.data_type,
                reserved,
                Generator.sanitize_csv_field(reg.name.replace(";", " - ")),
                Generator.sanitize_csv_field(reg.tag),
                reg.coef_a,
                reg.coef_b,
                Generator.sanitize_unit(reg.unit.replace(";", " - ")),
                reg.action,
            ]
        buf = io.StringIO(newline="")
        csv.writer(buf, delimiter=";", lineterminator="").writerow(fields)
        return buf.getvalue()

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
            return math.isfinite(float(val))
        except (ValueError, TypeError):
            return False

    @classmethod
    def load_source_csv(cls, source_path: Path) -> list[ModbusRegisterDef]:
        """Load and sanitize registers from an existing verified CSV definition."""
        regs: list[ModbusRegisterDef] = []
        text = decode_definition_bytes(source_path.read_bytes(), label=source_path.name)
        reader = csv.reader(io.StringIO(text, newline=""), delimiter=";")
        next(reader, None)  # Skip header
        for line_num, raw_row in enumerate(reader, start=2):
            if not raw_row or not any(raw_row):
                continue
            row = [cell.replace("\r", " ").replace("\n", " ").strip() for cell in raw_row]
            fc = row[1] if len(row) > 1 and row[1] else "3"
            addr = row[2] if len(row) > 2 and row[2] else "0"
            dtype = row[3] if len(row) > 3 and row[3] else "U16"
            res = row[4] if len(row) > 4 else ""
            name = Generator.sanitize_csv_field(
                (row[5] if len(row) > 5 else "").replace(";", " - ")
            )
            tag = Generator.sanitize_csv_field(row[6] if len(row) > 6 else "")
            raw_coef_a = row[7] if len(row) > 7 and row[7] else "1.000000"
            raw_coef_b = row[8] if len(row) > 8 and row[8] else "0.000000"
            raw_unit = row[9] if len(row) > 9 else ""
            unit = "" if raw_unit in ("None", "/", "-") else Generator.sanitize_unit(raw_unit)
            raw_action = row[10] if len(row) > 10 else ""
            if raw_action in cls.VALID_ACTION_CODES:
                action = raw_action
            else:
                if raw_action:
                    logger.warning(
                        "%s:%d: invalid Action %r defaulted to '4'",
                        source_path.name,
                        line_num,
                        raw_action,
                    )
                action = "4"

            if cls._is_numeric(raw_coef_a):
                coef_a = raw_coef_a
            else:
                logger.warning(
                    "%s:%d: non-numeric CoefA %r defaulted to '1.000000'",
                    source_path.name,
                    line_num,
                    raw_coef_a,
                )
                coef_a = "1.000000"
            if cls._is_numeric(raw_coef_b):
                coef_b = raw_coef_b
            else:
                logger.warning(
                    "%s:%d: non-numeric CoefB %r defaulted to '0.000000'",
                    source_path.name,
                    line_num,
                    raw_coef_b,
                )
                coef_b = "0.000000"
            if not fc or fc not in ("1", "2", "3", "4"):
                logger.warning(
                    "%s:%d: invalid FC %r defaulted to '3'",
                    source_path.name,
                    line_num,
                    fc,
                )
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
    def _model_header_name(cls, model: str) -> str:
        """Return the model label written into column 4 of the CSV header."""
        return model

    @classmethod
    def format_header(cls, category: str, model: str) -> str:
        """Format the 11-column header for a Webdyn Modbus definition file."""
        return (
            f"{cls.PROTOCOL};{cls.clean_cell(category)};"
            f"{cls.clean_cell(cls.MANUFACTURER)};{cls.clean_cell(model)};;;;;;;"
        )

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
    def _find_source(
        cls,
        repo_root: Path,
        local_name: str,
        network_rel_path: str,
        *,
        prod_index: DefinitionIndex | None = None,
    ) -> Path | None:
        """Find source CSV either in local production directory or on network share."""
        prod_dir = repo_root / "production"
        p_local = (
            prod_index.find(local_name)
            if prod_index is not None
            else find_definition_file(prod_dir, local_name)
        )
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

    @classmethod
    def get_model_definitions(
        cls, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """Return certified model definitions mapped to (Category, Filename, Registers)."""
        raise NotImplementedError

    @classmethod
    def generate_all(cls, repo_root: Path, output_root: Path | None = None) -> dict[str, Path]:
        """Generate and synchronize all certified vendor definitions across the repository."""
        models = cls.get_model_definitions(repo_root)
        output_paths: dict[str, Path] = {}
        out_root = output_root if output_root is not None else repo_root

        prod_dir = out_root / "production"
        def_dir = out_root / "Definitions"
        vendor_def_dir = def_dir / cls.MANUFACTURER
        gen_dir = out_root / "generated_definitions"
        tag_dir = out_root / "tagged_definitions"

        for d in (prod_dir, def_dir, vendor_def_dir, gen_dir, tag_dir):
            d.mkdir(parents=True, exist_ok=True)

        for model, (cat, filename, regs) in models.items():
            prod_file = prod_dir / filename
            cls.write_definition_file(prod_file, cat, cls._model_header_name(model), regs)
            output_paths[model] = prod_file

            for target_dir in (vendor_def_dir, def_dir, gen_dir, tag_dir):
                atomic_copy_file(prod_file, target_dir / filename)

        return output_paths


class BaseSearchVendorEngine(BaseCategoryVendorEngine):
    """Base vendor engine resolving sources across standard repo directories and share."""

    CLEAN_ROW_CELLS: bool = True

    @classmethod
    def _find_source(
        cls,
        repo_root: Path,
        filename: str,
        *,
        index_cache: dict[str, DefinitionIndex] | None = None,
    ) -> Path | None:
        """Find source CSV file searching across standard project search paths."""
        for sub in cls._SEARCH_SUBDIRS:
            sub_dir = repo_root / sub
            if index_cache is not None:
                idx = index_cache.get(sub)
                if idx is None:
                    idx = DefinitionIndex(sub_dir)
                    index_cache[sub] = idx
                cand = idx.find(filename)
            else:
                cand = find_definition_file(sub_dir, filename)
            if cand.is_file():
                return cand
        if repo_root.is_dir():
            if index_cache is not None:
                root_idx = index_cache.get("__root__")
                if root_idx is None:
                    root_idx = DefinitionIndex(repo_root, ignored_dirs=cls._IGNORED_WALK_DIRS)
                    index_cache["__root__"] = root_idx
                cand = root_idx.find(filename)
                if cand.is_file():
                    return cand
            else:
                resolved_root = repo_root.resolve()
                for dirpath, dirs, files in os.walk(repo_root):
                    dirs[:] = sorted(d for d in dirs if d not in cls._IGNORED_WALK_DIRS)
                    if filename in files:
                        cand = Path(dirpath) / filename
                        if cand.resolve().is_relative_to(resolved_root) and cand.is_file():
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

    def _load_specs(
        self,
        repo_root: Path,
        specs: Sequence[tuple[str, str, str, str]],
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """Compile model definitions from ``(model_key, category, out_name, src_name)`` specs."""
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}
        index_cache: dict[str, DefinitionIndex] = {}
        for model_key, category, out_name, src_name in specs:
            src = self._find_source(repo_root, src_name, index_cache=index_cache)
            if src and src.exists():
                models[model_key] = (category, out_name, self.load_source_csv(src))
        return models

    def get_model_definitions(
        self, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """Compile and return all vendor model definitions."""
        raise NotImplementedError

    def generate_all(self, repo_root: Path, output_root: Path | None = None) -> list[Path]:
        """Generate all certified vendor definitions into output directories."""
        generated: list[Path] = []
        models = self.get_model_definitions(repo_root)
        out_root = output_root if output_root is not None else repo_root

        vendor_dir = out_root / "Definitions" / self.MANUFACTURER
        mirror_dirs = (
            out_root / "production",
            out_root / "Definitions",
            out_root / "generated_definitions",
            out_root / "tagged_definitions",
        )

        for model_key, (category, out_name, regs) in models.items():
            primary = vendor_dir / out_name
            self.write_definition_file(primary, category, self._model_header_name(model_key), regs)
            generated.append(primary)
            for mirror_dir in mirror_dirs:
                atomic_copy_file(primary, mirror_dir / out_name)

        return generated


__all__ = [
    "BaseCategoryVendorEngine",
    "BaseProductionVendorEngine",
    "BaseSearchVendorEngine",
    "BaseVendorDefinitionsEngine",
    "ModbusRegisterDef",
]
