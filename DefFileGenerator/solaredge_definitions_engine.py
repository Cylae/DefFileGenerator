"""
Apollo-Standard Master Definition Engine for SolarEdge Inverters and Energy Meters.

Official Documentation Sources:
  1. SE33.3K SunSpec (with Regulation/Control): INV_SolarEdge_SE33.3K_SunSpec_regul.csv (69 registers)
  2. SE25K SunSpec: INV_SolarEdge_WPM01373E_SunSpec_inverter_SolarEdge_SE25K-RW00IBNJ4_0004.0019.0521_modbusRTU.csv (53 registers)
  3. SunSpec Generic: INV_SolarEdge_Modbus_Sunspec.csv (46 registers)
  4. 66KW Dual Inverter: INV_SolarEdge_66KW.csv (38 registers)
  5. Enhanced Power Control: INV_SolarEdge_EnhancedPowerControlBlock.csv (18 registers)
  6. Active Power Control: INV_SolarEdge_ActivePowerControl.csv (16 registers)
  7. SE Series Standard: INV_SolarEdge_SE_Series.csv (28 registers)
  8. SE-MTR-3Y Revenue Meter: MET_SolarEdge_SE-MTR-3Y-400V-A.csv (246 registers)

Strictly enforces:
  - Pillar 1: Strict UTF-8 without BOM.
  - Pillar 2: Strict CRLF (\\r\\n) line endings.
  - Pillar 3: Exact 11-column semicolon CSV schema with standard Webdyn header.
  - Pillar 4: Monotonic sequential 1..N row indexing.
  - Pillar 5: Valid Webdyn data types and canonical SunPM tags.
"""

from __future__ import annotations

import csv
import math
import os
import re
from dataclasses import dataclass
from pathlib import Path

from DefFileGenerator.def_gen import Generator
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


class SolarEdgeDefinitionsEngine:
    """Master engine for compiling certified SolarEdge equipment definitions."""

    MANUFACTURER: str = "SolarEdge"
    PROTOCOL: str = "Modbus"
    VALID_FUNCTION_CODES = frozenset({"1", "2", "3", "4"})
    VALID_ACTION_CODES = frozenset({"0", "1", "2", "4", "6", "7", "8", "9", "10"})

    @classmethod
    def clean_cell(cls, val: str) -> str:
        s = str(val).replace("\r", " ").replace("\n", " ").replace(";", " - ")
        return re.sub(r"\s+", " ", s).strip()

    @classmethod
    def format_row(cls, index: int, reg: ModbusRegisterDef) -> str:
        """Format a single register definition into an 11-column semicolon row."""
        return (
            f"{index};{reg.fc};{reg.address};{reg.data_type};{cls.clean_cell(reg.reserved)};"
            f"{cls.clean_cell(reg.name)};{cls.clean_cell(reg.tag)};{cls.clean_cell(reg.coef_a)};"
            f"{cls.clean_cell(reg.coef_b)};{cls.clean_cell(reg.unit)};{cls.clean_cell(reg.action)}"
        )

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
        registers: list[ModbusRegisterDef],
    ) -> None:
        """Write a definition file strictly adhering to the 5 Webdyn Pillars."""
        output_path.parent.mkdir(parents=True, exist_ok=True)
        lines = [cls.format_header(category, model)]
        for idx, reg in enumerate(registers, 1):
            lines.append(cls.format_row(idx, reg))

        content = "\r\n".join(lines) + "\r\n"
        with staged_text_output(str(output_path)) as output:
            output.write(content)

    @classmethod
    def load_source_csv(cls, source_path: Path) -> list[ModbusRegisterDef]:
        """Load and sanitize registers from an existing verified CSV definition."""
        regs: list[ModbusRegisterDef] = []
        with source_path.open(encoding="utf-8-sig", newline="") as fp:
            reader = csv.reader(fp, delimiter=";", strict=True)
            header = next(reader, None)
            if header is None or len(header) != 11:
                raise ValueError(f"SolarEdge source has an invalid 11-column header: {source_path}")
            for line_number, raw_row in enumerate(reader, 2):
                if not raw_row or not any(raw_row):
                    continue
                if len(raw_row) != 11:
                    raise ValueError(
                        f"SolarEdge source line {line_number} has {len(raw_row)} columns: {source_path}"
                    )
                row = [cell.replace("\r", " ").replace("\n", " ").strip() for cell in raw_row]
                fc = row[1]
                addr = row[2]
                dtype = row[3]
                res = row[4]
                name = row[5].replace(";", " - ")
                tag = row[6]
                raw_coef_a = row[7] or "1.000000"
                raw_coef_b = row[8] or "0.000000"
                unit = row[9] if row[9] not in ("None", "/", "-") else ""
                action = row[10]

                def _is_num(val: str) -> bool:
                    try:
                        return math.isfinite(float(val))
                    except ValueError:
                        return False

                if fc not in cls.VALID_FUNCTION_CODES:
                    raise ValueError(
                        f"SolarEdge source line {line_number} has invalid function code {fc!r}"
                    )
                if not Generator.validate_type(dtype):
                    raise ValueError(
                        f"SolarEdge source line {line_number} has invalid data type {dtype!r}"
                    )
                if not Generator.validate_address(addr, dtype):
                    raise ValueError(
                        f"SolarEdge source line {line_number} has invalid address {addr!r}"
                    )
                if action not in cls.VALID_ACTION_CODES:
                    raise ValueError(
                        f"SolarEdge source line {line_number} has invalid action code {action!r}"
                    )
                if not _is_num(raw_coef_a) or not _is_num(raw_coef_b):
                    raise ValueError(
                        f"SolarEdge source line {line_number} has non-numeric coefficients or non-finite values"
                    )
                coef_a = raw_coef_a
                coef_b = raw_coef_b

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
        if not regs:
            raise ValueError(f"SolarEdge source contains no registers: {source_path}")
        return regs

    @classmethod
    def _find_source(cls, repo_root: Path, filename: str) -> Path | None:
        """Find source CSV file searching across standard project search paths."""
        for sub in ("tagged_definitions", "Definitions", "production", "Definitions/Classic"):
            cand = find_definition_file(repo_root / sub, filename)
            if cand.is_file():
                return cand
        if repo_root.is_dir():
            for dirpath, dirs, files in os.walk(repo_root):
                dirs[:] = sorted(
                    d for d in dirs if d not in ("sources", ".git", ".venv", ".worktrees")
                )
                if filename in files:
                    cand = Path(dirpath) / filename
                    if cand.is_file():
                        return cand
        from DefFileGenerator.range_consolidator import resolve_consolidated_source

        consolidated = resolve_consolidated_source(repo_root, filename)
        if consolidated is not None:
            return consolidated
        if os.environ.get("ENABLE_NETWORK_SHARE_TESTS") == "1":
            net_path = Path(r"\\WDN-FILES.WEBDYN.COM\Support\Equipementiers\SolarEdge") / filename
            if net_path.exists():
                return net_path
        return None

    def get_model_definitions(
        self, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """Compile and return all SolarEdge model definitions."""
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}

        specs = [
            (
                "SE33.3K_SunSpec",
                "Inverter",
                "INV_SolarEdge_SE33.3K_SunSpec.csv",
                "INV_SolarEdge_SE33.3K_SunSpec_regul.csv",
            ),
            (
                "SE25K_SunSpec",
                "Inverter",
                "INV_SolarEdge_SE25K_SunSpec.csv",
                "INV_SolarEdge_WPM01373E_SunSpec_inverter_SolarEdge_SE25K-RW00IBNJ4_0004.0019.0521_modbusRTU.csv",
            ),
            (
                "SunSpec_Generic",
                "Inverter",
                "INV_SolarEdge_SunSpec_Generic.csv",
                "INV_SolarEdge_Modbus_Sunspec.csv",
            ),
            (
                "66KW",
                "Inverter",
                "INV_SolarEdge_66KW.csv",
                "INV_SolarEdge_66KW.csv",
            ),
            (
                "EnhancedPowerControl",
                "Inverter",
                "INV_SolarEdge_EnhancedPowerControl.csv",
                "INV_SolarEdge_EnhancedPowerControlBlock.csv",
            ),
            (
                "ActivePowerControl",
                "Inverter",
                "INV_SolarEdge_ActivePowerControl.csv",
                "INV_SolarEdge_ActivePowerControl.csv",
            ),
            (
                "SE_Series",
                "Inverter",
                "INV_SolarEdge_SE_Series.csv",
                "INV_SolarEdge_SE_Series.csv",
            ),
            (
                "SE-MTR-3Y-400V-A",
                "Meter",
                "MET_SolarEdge_SE-MTR-3Y-400V-A.csv",
                "MET_SolarEdge_SE-MTR-3Y-400V-A.csv",
            ),
            # Canonical production ranges retained outside the original eight
            # certification recipes.  These profiles are resolved from the
            # checked-in definition tree and therefore remain reproducible
            # without consulting the protected network share.
            (
                "SE33.3K",
                "Inverter",
                "INV_SolarEdge_SE33.3K_Generic.csv",
                "INV_SolarEdge_SE33.3K_Generic.csv",
            ),
            (
                "FromIndia",
                "Inverter",
                "INV_SolarEdge_FromIndia_Generic.csv",
                "INV_SolarEdge_FromIndia.csv",
            ),
            (
                "Modbus",
                "Inverter",
                "INV_SolarEdge_Modbus_Generic.csv",
                "INV_SolarEdge_Modbus_Sunspec.csv",
            ),
            (
                "Sunspec",
                "Inverter",
                "INV_SolarEdge_Sunspec_Generic.csv",
                "INV_SolarEdge_Sunspec.csv",
            ),
            (
                "STEPGUIDEL_SunSpec",
                "Inverter",
                "INV_SolarEdge_STEPGUIDEL_SunSpec_Generic.csv",
                "INV_SolarEdge_STEPGUIDEL_SunSpec_Generic.csv",
            ),
            (
                "EnhancedPowerControlBlock",
                "Inverter",
                "INV_SolarEdge_EnhancedPowerControlBlock_Generic.csv",
                "OTH_SolarEdge_EnhancedPowerControlBlock.csv",
            ),
        ]

        for model_key, category, out_name, src_name in specs:
            src = self._find_source(repo_root, src_name)
            if src and src.exists():
                regs = self.load_source_csv(src)
                models[model_key] = (category, out_name, regs)

        return models

    def generate_all(self, repo_root: Path, output_root: Path | None = None) -> list[Path]:
        """Generate all certified SolarEdge definitions into output directories."""
        generated: list[Path] = []
        models = self.get_model_definitions(repo_root)
        out_root = output_root if output_root is not None else repo_root

        output_dirs = [
            out_root / "Definitions" / "SolarEdge",
            out_root / "production",
            out_root / "Definitions",
            out_root / "generated_definitions",
            out_root / "tagged_definitions",
        ]

        for model_key, (category, out_name, regs) in models.items():
            model_header = "SE-Series" if model_key == "SE_Series" else model_key
            for out_dir in output_dirs:
                dest = out_dir / out_name
                self.write_definition_file(dest, category, model_header, regs)
                if out_dir == out_root / "Definitions" / "SolarEdge":
                    generated.append(dest)

        return generated
