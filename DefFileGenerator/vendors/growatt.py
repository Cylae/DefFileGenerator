"""
Apollo-Standard Master Definition Engine for Growatt Inverters and Energy Systems.

Official Documentation Sources:
  1. MAX 1500V / MAX-XLV Series: INV_Growatt_MAX1500V_MAX-XLV_Series.csv (468 registers)
  2. TL3-X Series: INV_Growatt_TL3-X_Series.csv (371 registers)
  3. MOD TL3-XH Storage/Hybrid Series: INV_Growatt_MOD_TL3-XH_Series.csv (409 registers)
  4. TL-X / TL-XH Single-Phase: INV_Growatt_TL-X_TL-XH_Series.csv (425 registers)
  5. 125kW Commercial / Utility: INV_Growatt_125kw.csv (156 registers)
  6. MAX Series Standard: INV_Growatt_MAX_Series.csv (29 registers)
  7. Power Management PM 5: INV_Growatt_PM_5.csv (203 registers)
  8. PV Inverter Protocol V3.14: INV_Growatt_PV_Inverter_V3.14.csv (136 registers)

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


class GrowattDefinitionsEngine(BaseSearchVendorEngine):
    """Master engine for compiling certified Growatt equipment definitions."""

    MANUFACTURER: str = "Growatt"
    NETWORK_SHARE_SUBDIR: str = "Growatt"

    def get_model_definitions(
        self, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """Compile and return all Growatt model definitions."""
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}

        specs = [
            (
                "MAX1500V_MAX-XLV_Series",
                "Inverter",
                "INV_Growatt_MAX1500V_MAX-XLV_Series.csv",
                "INV_Growatt_MAX1500V_MAX-XLV_Series.csv",
            ),
            (
                "TL3-X_Series",
                "Inverter",
                "INV_Growatt_TL3-X_Series.csv",
                "INV_Growatt_TL3-X_Series.csv",
            ),
            (
                "MOD_TL3-XH_Series",
                "Inverter",
                "INV_Growatt_MOD_TL3-XH_Series.csv",
                "INV_Growatt_MOD_TL3-XH_Series.csv",
            ),
            (
                "TL-X_TL-XH_Series",
                "Inverter",
                "INV_Growatt_TL-X_TL-XH_Series.csv",
                "INV_Growatt_TL-X_TL-XH_Series.csv",
            ),
            (
                "125kw",
                "Inverter",
                "INV_Growatt_125kw.csv",
                "INV_Growatt_125kw.csv",
            ),
            (
                "MAX_Series",
                "Inverter",
                "INV_Growatt_MAX_Series.csv",
                "INV_Growatt_MAX_Series.csv",
            ),
            (
                "PM_5",
                "Inverter",
                "INV_Growatt_PM_5.csv",
                "INV_Growatt_PM_5.csv",
            ),
            (
                "PV_Inverter_V3.14",
                "Inverter",
                "INV_Growatt_PV_Inverter_V3.14.csv",
                "INV_Growatt_PV_Inverter_V3.14.csv",
            ),
        ]

        for model_key, category, out_name, src_name in specs:
            src = self._find_source(repo_root, src_name)
            if src and src.exists():
                regs = self.load_source_csv(src)
                models[model_key] = (category, out_name, regs)

        return models

    def generate_all(self, repo_root: Path, output_root: Path | None = None) -> list[Path]:
        """Generate all certified Growatt definitions into output directories."""
        generated: list[Path] = []
        models = self.get_model_definitions(repo_root)
        out_root = output_root if output_root is not None else repo_root

        output_dirs = [
            out_root / "Definitions" / "Growatt",
            out_root / "production",
            out_root / "Definitions",
            out_root / "generated_definitions",
            out_root / "tagged_definitions",
        ]

        for model_key, (category, out_name, regs) in models.items():
            model_header = "MAX-Series" if model_key == "MAX_Series" else model_key
            for out_dir in output_dirs:
                dest = out_dir / out_name
                self.write_definition_file(dest, category, model_header, regs)
                if out_dir == out_root / "Definitions" / "Growatt":
                    generated.append(dest)

        return generated
