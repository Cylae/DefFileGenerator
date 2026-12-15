"""
Apollo-Standard Master Definition Engine for Socomec Energy Meters and Network Analyzers.

Official Documentation Sources:
  1. Diris A10: MET_Socomec_Diris_A10.csv (73 registers)
  2. Diris A40: MET_SOCOMEC_Diris_A40.csv (73 registers)
  3. Diris Axx Multi-Phase: MET_Socomec_Diris_Axx.csv (73 registers)
  4. Diris B10: MET_SOCOMEC_DIRIS_B10.csv (68 registers)
  5. Diris B30: MET_Socomec_Diris_B30.csv (83 registers)
  6. Diris Digiware I35: MET_SOCOMEC_DIRIS_DIGIWARE_I35.csv (46 registers)
  7. Countis E23: MET_SOCOMEC_COUNTIS_E23.csv (27 registers)
  8. Countis E27: MET_Socomec_COUNTIS_E27.csv (33 registers)
  9. Countis E33 / E43: MET_Socomec_Countis_E33_E43.csv (73 registers)
  10. Countis E50 / E53: MET_Socomec_COUNTIS_E50-E53.csv (43 registers)
  11. Countis P44: MET_Socomec_Countis_P44.csv (43 registers)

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


class SocomecDefinitionsEngine(BaseSearchVendorEngine):
    """Master engine for compiling certified Socomec equipment definitions."""

    MANUFACTURER: str = "Socomec"
    NETWORK_SHARE_SUBDIR: str = "Socomec"

    def get_model_definitions(
        self, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """Compile and return all Socomec model definitions."""
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}

        specs = [
            (
                "Diris_A10",
                "Meter",
                "MET_Socomec_Diris_A10.csv",
                "MET_Socomec_Diris_A10.csv",
            ),
            (
                "Diris_A40",
                "Meter",
                "MET_Socomec_Diris_A40.csv",
                "MET_SOCOMEC_Diris_A40.csv",
            ),
            (
                "Diris_Axx",
                "Meter",
                "MET_Socomec_Diris_Axx.csv",
                "MET_Socomec_Diris_Axx.csv",
            ),
            (
                "Diris_B10",
                "Meter",
                "MET_Socomec_Diris_B10.csv",
                "MET_SOCOMEC_DIRIS_B10.csv",
            ),
            (
                "Diris_B30",
                "Meter",
                "MET_Socomec_Diris_B30.csv",
                "MET_Socomec_Diris_B30.csv",
            ),
            (
                "Diris_Digiware_I35",
                "Meter",
                "MET_Socomec_Diris_Digiware_I35.csv",
                "MET_SOCOMEC_DIRIS_DIGIWARE_I35.csv",
            ),
            (
                "Countis_E23",
                "Meter",
                "MET_Socomec_Countis_E23.csv",
                "MET_SOCOMEC_COUNTIS_E23.csv",
            ),
            (
                "Countis_E27",
                "Meter",
                "MET_Socomec_Countis_E27.csv",
                "MET_Socomec_COUNTIS_E27.csv",
            ),
            (
                "Countis_E33_E43",
                "Meter",
                "MET_Socomec_Countis_E33_E43.csv",
                "MET_Socomec_Countis_E33_E43.csv",
            ),
            (
                "Countis_E50_E53",
                "Meter",
                "MET_Socomec_Countis_E50_E53.csv",
                "MET_Socomec_COUNTIS_E50-E53.csv",
            ),
            (
                "Countis_P44",
                "Meter",
                "MET_Socomec_Countis_P44.csv",
                "MET_Socomec_Countis_P44.csv",
            ),
        ]

        for model_key, category, out_name, src_name in specs:
            src = self._find_source(repo_root, src_name)
            if src and src.exists():
                regs = self.load_source_csv(src)
                models[model_key] = (category, out_name, regs)

        return models

    def generate_all(self, repo_root: Path, output_root: Path | None = None) -> list[Path]:
        """Generate all certified Socomec definitions into output directories."""
        generated: list[Path] = []
        models = self.get_model_definitions(repo_root)
        out_root = output_root if output_root is not None else repo_root

        output_dirs = [
            out_root / "Definitions" / "Socomec",
            out_root / "production",
            out_root / "Definitions",
            out_root / "generated_definitions",
            out_root / "tagged_definitions",
        ]

        for model_key, (category, out_name, regs) in models.items():
            for out_dir in output_dirs:
                dest = out_dir / out_name
                self.write_definition_file(dest, category, model_key, regs)
                if out_dir == out_root / "Definitions" / "Socomec":
                    generated.append(dest)

        return generated
