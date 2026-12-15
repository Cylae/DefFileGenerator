"""
Apollo-Standard Master Definition Engine for Fronius Inverters, Smart Meters, and Sensors.

Official Documentation Sources:
  1. Gen24 / Primo / Symo (Float): INV_Fronius_Gen24_Primo_Symo_Inverter_Register_Map_Float.csv (262 registers)
  2. Gen24 / Primo / Symo (Int+SF): INV_Fronius_Gen24_Primo_Symo_Inverter_Register_Map_Int_SF.csv (269 registers)
  3. Symo GEN24 Plus: INV_Fronius_Fronius_SunSpec_inverter_Fronius_Symo_GEN24.csv (223 registers)
  4. Tauro 50-3-D: INV_Fronius_Tauro_50-3-D_1.35.4-1_Float.csv (193 registers)
  5. Tauro ECO 100-3-D: INV_Fronius_WPM01A481_Fronius_Tauro_ECO_100-3-D.csv (167 registers)
  6. Symo 10.0-20.0-3-M: INV_Fronius_WPM018C3D_Fronius_Symo_10.0-3-M.csv (177 registers)
  7. Verto 3MPPT: INV_Fronius_Verto_Inverter_Register_Map_3MPPT_Float.csv (279 registers)
  8. Verto 4MPPT: INV_Fronius_Verto_Inverter_Register_Map_4MPPT_Float.csv (299 registers)
  9. ECO Series: INV_Fronius_ECO_Inverter_Register_Map_Int_SF.csv (257 registers)
  10. Smart Meter TS (Float): MET_Fronius_Smart_Meter_Register_Map_Float.csv (144 registers)
  11. Smart Meter (Int+SF): MET_Fronius_Smart_Meter_Register_Map_Int_SF.csv (165 registers)
  12. Smart Meter 50kA-3: MET_Fronius_WPM01A481_Fronius_Smart_Meter_50kA-3.csv (72 registers)
  13. Sensor Card: SEN_Fronius_IG_Sensor_Card_Register_Map_Float_and_Int_SF_v1.0.csv (54 registers)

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


class FroniusDefinitionsEngine(BaseSearchVendorEngine):
    """Master engine for compiling certified Fronius equipment definitions."""

    MANUFACTURER: str = "Fronius"
    NETWORK_SHARE_SUBDIR: str = "Fronius"

    def get_model_definitions(
        self, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """Compile and return all Fronius model definitions."""
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}

        specs = [
            (
                "Gen24_Primo_Symo_Float",
                "Inverter",
                "INV_Fronius_Gen24_Primo_Symo_Float.csv",
                "INV_Fronius_Gen24_Primo_Symo_Inverter_Register_Map_Float.csv",
            ),
            (
                "Gen24_Primo_Symo_IntSF",
                "Inverter",
                "INV_Fronius_Gen24_Primo_Symo_IntSF.csv",
                "INV_Fronius_Gen24_Primo_Symo_Inverter_Register_Map_Int_SF.csv",
            ),
            (
                "Symo_GEN24_Plus",
                "Inverter",
                "INV_Fronius_Symo_GEN24_Plus.csv",
                "INV_Fronius_Fronius_SunSpec_inverter_Fronius_Symo_GEN24.csv",
            ),
            (
                "Tauro_50-3-D",
                "Inverter",
                "INV_Fronius_Tauro_50-3-D.csv",
                "INV_Fronius_Tauro_50-3-D_1.35.4-1_Float.csv",
            ),
            (
                "Tauro_ECO_100-3-D",
                "Inverter",
                "INV_Fronius_Tauro_ECO_100-3-D.csv",
                "INV_Fronius_WPM01A481_Fronius_Tauro_ECO_100-3-D.csv",
            ),
            (
                "Symo_10_20",
                "Inverter",
                "INV_Fronius_Symo_10_20.csv",
                "INV_Fronius_WPM018C3D_Fronius_Symo_10.0-3-M.csv",
            ),
            (
                "Verto_3MPPT",
                "Inverter",
                "INV_Fronius_Verto_3MPPT.csv",
                "INV_Fronius_Verto_Inverter_Register_Map_3MPPT_Float.csv",
            ),
            (
                "Verto_4MPPT",
                "Inverter",
                "INV_Fronius_Verto_4MPPT.csv",
                "INV_Fronius_Verto_Inverter_Register_Map_4MPPT_Float.csv",
            ),
            (
                "ECO_Series",
                "Inverter",
                "INV_Fronius_ECO_Series.csv",
                "INV_Fronius_ECO_Inverter_Register_Map_Int_SF.csv",
            ),
            (
                "Smart_Meter_TS",
                "Meter",
                "MET_Fronius_Smart_Meter_TS.csv",
                "MET_Fronius_Smart_Meter_Register_Map_Float.csv",
            ),
            (
                "Smart_Meter_IntSF",
                "Meter",
                "MET_Fronius_Smart_Meter_IntSF.csv",
                "MET_Fronius_Smart_Meter_Register_Map_Int_SF.csv",
            ),
            (
                "Smart_Meter_50kA",
                "Meter",
                "MET_Fronius_Smart_Meter_50kA-3.csv",
                "MET_Fronius_WPM01A481_Fronius_Smart_Meter_50kA-3.csv",
            ),
            (
                "Sensor_Card",
                "Sensor",
                "SEN_Fronius_Sensor_Card.csv",
                "SEN_Fronius_IG_Sensor_Card_Register_Map_Float_and_Int_SF_v1.0.csv",
            ),
        ]

        for model_key, category, out_name, src_name in specs:
            src = self._find_source(repo_root, src_name)
            if src and src.exists():
                regs = self.load_source_csv(src)
                models[model_key] = (category, out_name, regs)

        return models

    def generate_all(self, repo_root: Path, output_root: Path | None = None) -> list[Path]:
        """Generate all certified Fronius definitions into output directories."""
        generated: list[Path] = []
        models = self.get_model_definitions(repo_root)
        out_root = output_root if output_root is not None else repo_root

        output_dirs = [
            out_root / "Definitions" / "Fronius",
            out_root / "production",
            out_root / "Definitions",
            out_root / "generated_definitions",
            out_root / "tagged_definitions",
        ]

        for model_key, (category, out_name, regs) in models.items():
            for out_dir in output_dirs:
                dest = out_dir / out_name
                self.write_definition_file(dest, category, model_key, regs)
                if out_dir == out_root / "Definitions" / "Fronius":
                    generated.append(dest)

        return generated
