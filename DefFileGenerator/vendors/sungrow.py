"""
Apollo-Standard Master Definition Engine for Sungrow Inverters, Batteries & Loggers.

Official Documentation Sources:
  1. PowerStack ST255CS: Sungrow_Battery_v3.csv & PowerStack-ST255CS-2H User Manual.pdf (1,442 registers)
  2. LC3000 ESS: LC3000.csv & TI_20251013_LC300_Modbus Communication Protocol_V8_EN.xlsx (916 registers)
  3. FullMap v2: Sungrow_Battery_v2.csv (801 registers)
  4. Standard Battery: Sungrow_Battery.csv & SBR096-256-UEN-Ver12.pdf (172 registers)
  5. SG Series Generic: INV_SUNGROW_GENERIC_V.1.1.58.csv & SG30_33_40_50CX-UEN-Ver18-202106.pdf (200 registers)
  6. SG Series: INV_Sungrow_SG_Series.csv (29 registers)
  7. Generic Inverter: INV_SUNGROW_GENERIC.csv (164 registers)
  8. Logger 1000 / 3000: MODBUS_SUNGROW_Logger1000-3000.csv & TI_20210113_Logger_Communication Protocol_V1.0.2.5_EN.pdf (50 registers)
  9. EMS300CP: TI_20241202_EMS300CP_IEC104&Modbus Communication Protocol_CN&EN.xlsx (694 registers)
  10. LC300 Modbus: TI_20251013_LC300_Modbus Communication Protocol_V8_EN.xlsx (813 registers)
  11. PV Combiner Box: SUNGROW_PVCombinerBox.csv (64 registers)

Strictly enforces:
  - Pillar 1: Strict UTF-8 without BOM.
  - Pillar 2: Strict CRLF (\\r\\n) line endings.
  - Pillar 3: Exact 11-column semicolon CSV schema with standard Webdyn header.
  - Pillar 4: Monotonic sequential 1..N row indexing.
  - Pillar 5: Valid Webdyn data types and canonical SunPM tags.
"""

from __future__ import annotations

import logging
from pathlib import Path

from DefFileGenerator.io_utils import DefinitionIndex
from DefFileGenerator.vendors._base import (
    BaseProductionVendorEngine,
)
from DefFileGenerator.vendors._base import (
    ModbusRegisterDef as ModbusRegisterDef,
)


class SungrowDefinitionsEngine(BaseProductionVendorEngine):
    """Master engine for compiling certified Sungrow equipment definitions."""

    MANUFACTURER: str = "Sungrow"
    NETWORK_SHARE_SUBDIR: str = "Sungrow"

    @classmethod
    def _model_header_name(cls, model: str) -> str:
        return "SG-Series" if model == "SG_Series" else model

    @classmethod
    def _load_csv_source(cls, src: Path | None, model_name: str) -> list[ModbusRegisterDef] | None:
        """Load a Sungrow source CSV, skipping non-CSV fallback paths with a warning."""
        if src is None:
            return None
        if src.suffix.lower() != ".csv":
            logging.warning("Skipping non-CSV Sungrow source for %s: %s", model_name, src)
            return None
        return cls.load_source_csv(src)

    @classmethod
    def get_model_definitions(
        cls, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """Return certified Sungrow model definitions mapped to (Category, Filename, Registers)."""
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}
        prod_index = DefinitionIndex(repo_root / "production")

        specs: tuple[tuple[str, str, str, str, str], ...] = (
            (
                "PowerStack_ST255CS",
                "Battery",
                "BAT_Sungrow_PowerStack_ST255CS.csv",
                "BAT_Sungrow_v3.csv",
                "Modbus/Battery/Sungrow_Battery_v3.csv",
            ),
            (
                "LC3000",
                "Battery",
                "BAT_Sungrow_LC3000.csv",
                "BAT_Sungrow_LC3000.csv",
                "Modbus/Battery/LC3000.csv",
            ),
            (
                "FullMap_v2",
                "Battery",
                "BAT_Sungrow_FullMap_v2.csv",
                "BAT_Sungrow_v2.csv",
                "Modbus/Battery/Sungrow_Battery_v2.csv",
            ),
            (
                "Battery",
                "Battery",
                "BAT_Sungrow_Battery.csv",
                "BAT_Sungrow_Battery.csv",
                "Modbus/Battery/Sungrow_Battery.csv",
            ),
            (
                "SG_Series_Generic",
                "Inverter",
                "INV_Sungrow_SG_Series_Generic.csv",
                "INV_Sungrow_GENERIC_V.1.1.58.csv",
                "Modbus/old/INV_SUNGROW_GENERIC_V.1.1.58.csv",
            ),
            (
                "SG_Series",
                "Inverter",
                "INV_Sungrow_SG_Series.csv",
                "INV_Sungrow_SG_Series.csv",
                "Modbus/Inverter/INV_SUNGROW_GENERIC.csv",
            ),
            (
                "Generic",
                "Inverter",
                "INV_Sungrow_Generic.csv",
                "INV_Sungrow_Generic.csv",
                "Modbus/Inverter/INV_SUNGROW_GENERIC.csv",
            ),
            (
                "Logger1000_3000",
                "Logger",
                "COM_Sungrow_Logger1000_3000.csv",
                "COM_Sungrow_MODBUS_SUNGROW_Logger1000-3000.csv",
                "Modbus/Logger/MODBUS_SUNGROW_Logger1000-3000.csv",
            ),
            (
                "EMS300CP",
                "Logger",
                "COM_Sungrow_EMS300CP.csv",
                "COM_Sungrow_TI_20241202_EMS300CP_IEC104_Modbus_Communication_Protocol_P014_software_version_CN_EN.csv",
                "Modbus/Battery/Sources/TI_20241202_EMS300CP_IEC104&Modbus Communication Protocol（P014 software version）_CN&EN.xlsx",
            ),
            (
                "LC300_Modbus",
                "Logger",
                "COM_Sungrow_LC300_Modbus.csv",
                "COM_Sungrow_TI_20251013_LC300_Modbus_Communication_Protocol_V8_EN.csv",
                "Modbus/Battery/Sources/TI_20251013_LC300_Modbus Communication Protocol_V8_EN.xlsx",
            ),
            (
                "PVCombinerBox",
                "Other",
                "OTH_Sungrow_PVCombinerBox.csv",
                "INV_Sungrow_PVCombinerBox.csv",
                "Modbus/PV Combiner box with 24 inputs/SUNGROW_PVCombinerBox.csv",
            ),
        )

        for model_key, category, out_name, prod_name, fallback_rel in specs:
            src = cls._find_source(repo_root, prod_name, fallback_rel, prod_index=prod_index)
            regs = cls._load_csv_source(src, model_key)
            if regs is not None:
                models[model_key] = (category, out_name, regs)

        return models
