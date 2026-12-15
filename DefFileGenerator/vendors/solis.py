"""
Apollo-Standard Master Definition Engine for Solis / Ginlong Solar Inverters.

Official Documentation Sources:
  1. Solis Generic GridTied Master: INV_Ginlong_Solis_SOLIS_GENERIC_GridTied.csv (690 registers)
  2. Solis Generic String Standard: INV_Ginlong_Solis_SOLIS_GENERIC.csv (455 registers)
  3. Solis SunSpec 25-66K Commercial: INV_Ginlong_Solis_sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.csv (308 registers)
  4. Solis Inverter Standard: INV_Solis_Inverter.csv (93 registers)
  5. Solis 50/25 SunPM: INV_Ginlong_Solis_MODBUS_solis_50_25_sunPM.csv (47 registers)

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


class SolisDefinitionsEngine(BaseSearchVendorEngine):
    """Master engine for compiling certified Solis / Ginlong equipment definitions."""

    MANUFACTURER: str = "Solis"
    NETWORK_SHARE_SUBDIR: str = "Solis"

    def get_model_definitions(
        self, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """Compile and return all Solis model definitions."""
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}

        specs = [
            (
                "SOLIS_GENERIC_GridTied",
                "Inverter",
                "INV_Solis_SOLIS_GENERIC_GridTied.csv",
                "INV_Ginlong_Solis_SOLIS_GENERIC_GridTied.csv",
            ),
            (
                "SOLIS_GENERIC",
                "Inverter",
                "INV_Solis_SOLIS_GENERIC.csv",
                "INV_Ginlong_Solis_SOLIS_GENERIC.csv",
            ),
            (
                "SunSpec_25_66K",
                "Inverter",
                "INV_Solis_SunSpec_25_66K.csv",
                "INV_Ginlong_Solis_sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.csv",
            ),
            (
                "Inverter_Standard",
                "Inverter",
                "INV_Solis_Inverter.csv",
                "INV_Solis_Inverter.csv",
            ),
            (
                "Solis_50_25_SunPM",
                "Inverter",
                "INV_Solis_50_25_SunPM.csv",
                "INV_Ginlong_Solis_MODBUS_solis_50_25_sunPM.csv",
            ),
        ]

        for model_key, category, out_name, src_name in specs:
            src = (
                self._find_source(repo_root, src_name)
                or self._find_source(repo_root, out_name)
                or self._find_source(repo_root, f"{out_name[:-4]}_Generic.csv")
            )
            if src and src.exists():
                regs = self.load_source_csv(src)
                models[model_key] = (category, out_name, regs)

        return models

    def generate_all(self, repo_root: Path, output_root: Path | None = None) -> list[Path]:
        """Generate all certified Solis definitions into output directories."""
        generated: list[Path] = []
        models = self.get_model_definitions(repo_root)
        out_root = output_root if output_root is not None else repo_root

        output_dirs = [
            out_root / "Definitions" / "Solis",
            out_root / "production",
            out_root / "Definitions",
            out_root / "generated_definitions",
            out_root / "tagged_definitions",
        ]

        for model_key, (category, out_name, regs) in models.items():
            for out_dir in output_dirs:
                dest = out_dir / out_name
                self.write_definition_file(dest, category, model_key, regs)
                if out_dir == out_root / "Definitions" / "Solis":
                    generated.append(dest)

        return generated
