"""
Apollo-Standard Master Definition Engine for Schneider Electric Meters and Inverters.

Official Documentation Sources:
  1. PM5xxx Master Series: MET_Schneider_METER_SCHNEIDER_PM5xxx.csv (875 registers)
  2. iEM3400 / iEM3500 Series: MET_Schneider_iEM3400_3500.csv (140 registers)
  3. iEM3000 Series (iEM3100..3300): MET_Schneider_iem3000.csv (55 registers)
  4. EM1200 / EM1220: MET_Schneider_EM1200.csv (96 registers)
  5. PowerLogic PMC: MET_Schneider_PMC.csv (517 registers)
  6. Protection Relay P5: MET_Schneider_RELAYP5.csv (57 registers)
  7. Conext CL (30/33/50): INV_Schneider_Conext_CL_30-33-50.csv (61 registers)
  8. Conext Core XC Central: INV_Schneider_CONEXT_CORE_XC_RTU.csv (210 registers)
  9. SunSpec Generic Inverter: INV_Schneider_SunSpec.csv (55 registers)

Strictly enforces:
  - Pillar 1: Strict UTF-8 without BOM.
  - Pillar 2: Strict CRLF (\\r\\n) line endings.
  - Pillar 3: Exact 11-column semicolon CSV schema with standard Webdyn header.
  - Pillar 4: Monotonic sequential 1..N row indexing.
  - Pillar 5: Valid Webdyn data types and canonical SunPM tags.
"""

from __future__ import annotations

from pathlib import Path

from DefFileGenerator.vendors._base import (
    BaseSearchVendorEngine,
)
from DefFileGenerator.vendors._base import (
    ModbusRegisterDef as ModbusRegisterDef,
)


class SchneiderDefinitionsEngine(BaseSearchVendorEngine):
    """Master engine for compiling certified Schneider Electric equipment definitions."""

    MANUFACTURER: str = "Schneider"
    NETWORK_SHARE_SUBDIR: str = "Schneider"

    def get_model_definitions(
        self, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """Compile and return all Schneider Electric model definitions."""
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}

        specs = [
            (
                "PM5xxx_Series",
                "Meter",
                "MET_Schneider_PM5xxx_Series.csv",
                "MET_Schneider_METER_SCHNEIDER_PM5xxx.csv",
            ),
            (
                "iEM3400_3500",
                "Meter",
                "MET_Schneider_iEM3400_3500.csv",
                "MET_Schneider_iEM3400_3500.csv",
            ),
            (
                "iEM3000",
                "Meter",
                "MET_Schneider_iEM3000.csv",
                "MET_Schneider_iem3000.csv",
            ),
            (
                "EM1200",
                "Meter",
                "MET_Schneider_EM1200.csv",
                "MET_Schneider_EM1200.csv",
            ),
            (
                "PowerLogic_PMC",
                "Meter",
                "MET_Schneider_PowerLogic_PMC.csv",
                "MET_Schneider_PMC.csv",
            ),
            (
                "RELAYP5",
                "Meter",
                "MET_Schneider_RELAYP5.csv",
                "MET_Schneider_RELAYP5.csv",
            ),
            (
                "Conext_CL",
                "Inverter",
                "INV_Schneider_Conext_CL.csv",
                "INV_Schneider_Conext_CL_30-33-50.csv",
            ),
            (
                "CONEXT_CORE_XC",
                "Inverter",
                "INV_Schneider_CONEXT_CORE_XC.csv",
                "INV_Schneider_CONEXT_CORE_XC_RTU.csv",
            ),
            (
                "SunSpec",
                "Inverter",
                "INV_Schneider_SunSpec.csv",
                "INV_Schneider_SunSpec.csv",
            ),
        ]

        for model_key, category, out_name, src_name in specs:
            src = self._find_source(repo_root, src_name)
            if src and src.exists():
                regs = self.load_source_csv(src)
                models[model_key] = (category, out_name, regs)

        return models

    def generate_all(self, repo_root: Path, output_root: Path | None = None) -> list[Path]:
        """Generate all certified Schneider definitions into output directories."""
        generated: list[Path] = []
        models = self.get_model_definitions(repo_root)
        out_root = output_root if output_root is not None else repo_root

        output_dirs = [
            out_root / "Definitions" / "Schneider",
            out_root / "production",
            out_root / "Definitions",
            out_root / "generated_definitions",
            out_root / "tagged_definitions",
        ]

        for model_key, (category, out_name, regs) in models.items():
            for out_dir in output_dirs:
                dest = out_dir / out_name
                self.write_definition_file(dest, category, model_key, regs)
                if out_dir == out_root / "Definitions" / "Schneider":
                    generated.append(dest)

        return generated
