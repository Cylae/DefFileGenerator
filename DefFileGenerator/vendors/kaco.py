"""
Apollo-Standard Master Definition Engine for KACO new energy Inverters.

Official Documentation Sources:
  1. blueplanet 125 NX3 M10: 95308-LOGNON_SunSpec_inverter_KACO_new_energy_blueplanet_125_NX3_M10_IEC_5.0.3.3-ec484f_modbusRTU.csv (928 registers)
  2. blueplanet 100 NX3 M8: SunSpec_inverter_KACO_new_energy_blueplanet_100_NX3_M8_IEC_5.0.3.3-ec484f_modbusRTU.csv (908 registers)
  3. blueplanet 125 TL3: WPM00D3FF_SunSpec_inverter_KACO_new_energy_blueplanet_125_TL3_02.37-17d56298_modbusTCP.csv (828 registers)
  4. blueplanet 50.0 TL3: GOUSSARD_SunSpec_inverter_KACO_new_energy_blueplanet_50.0_TL3_WM_V5.24_modbusTCP.csv (628 registers)
  5. blueplanet 50.0 NX3 M5: WPM016888_SunSpec_inverter_KACO_new_energy_bp_50.0_NX3_M5_V610-03030-04__modbusRTU.csv (197 registers)
  6. blueplanet 20.0 TL3: MOURLON_SunSpec_inverter_KACO_new_energy_blueplanet_20.0_TL3_V5.20_modbusTCP__1.csv (697 registers)
  7. blueplanet 15.0 TL3: CHRISTIANS_SunSpec_inverter_KACO_new_energy_blueplanet_15.0_TL3_V5.20_modbusTCP__1.csv (638 registers)
  8. blueplanet NX1: Kaco_NX1-NX3_ModbusRTU.csv / KACO_NX1.csv (182 registers)
  9. blueplanet NX3: Kaco_NX1-NX3_ModbusRTU.csv (182 registers)
  10. Powador 60.0 TL3: CHRISTIAENS_SunSpec_inverter_KACO_new_energy_Powador_60.0_TL3_V3.52_modbusTCP.csv (101 registers)
  11. Powador 360TL: EGUZON_KAC_Inverter_KAC_360TL.csv (43 registers)
  12. Powador 600TL: EGUZON_KAC_Inverter_KAC_600TL.csv (43 registers)

Strictly enforces:
  - Pillar 1: Strict UTF-8 without BOM.
  - Pillar 2: Strict CRLF (\\r\\n) line endings.
  - Pillar 3: Exact 11-column semicolon CSV schema with standard Webdyn header.
  - Pillar 4: Monotonic sequential 1..N row indexing.
  - Pillar 5: Valid Webdyn data types and canonical SunPM tags.
"""

from __future__ import annotations

from pathlib import Path

from DefFileGenerator.io_utils import DefinitionIndex
from DefFileGenerator.vendors._base import (
    BaseProductionVendorEngine,
)
from DefFileGenerator.vendors._base import (
    ModbusRegisterDef as ModbusRegisterDef,
)


class KacoDefinitionsEngine(BaseProductionVendorEngine):
    """Master engine for compiling certified KACO new energy equipment definitions."""

    MANUFACTURER: str = "Kaco"
    NETWORK_SHARE_SUBDIR: str = "Kaco"

    @classmethod
    def get_model_definitions(
        cls, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """Return certified Kaco model definitions mapped to (Category, Filename, Registers)."""
        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}
        prod_index = DefinitionIndex(repo_root / "production")

        # 1. blueplanet 125 NX3 M10 SunSpec
        src = cls._find_source(
            repo_root,
            "INV_Kaco_95308-LOGNON_SunSpec_inverter_KACO_new_energy_blueplanet_125_NX3_M10_IEC_5.0.3.3-ec484f_modbusRTU.csv",
            "Modbus/95308-LOGNON_SunSpec_inverter_KACO_new_energy_blueplanet_125_NX3_M10_IEC_5.0.3.3-ec484f_modbusRTU.csv",
            prod_index=prod_index,
        )
        if src:
            models["blueplanet_125_NX3_M10"] = (
                "Inverter",
                "INV_Kaco_blueplanet_125_NX3_M10.csv",
                cls.load_source_csv(src),
            )

        # 2. blueplanet 100 NX3 M8 SunSpec
        src = cls._find_source(
            repo_root,
            "INV_Kaco_SunSpec_inverter_KACO_new_energy_blueplanet_100_NX3_M8_IEC_5.0.3.3-ec484f_modbusRTU.csv",
            "Modbus/SunSpec_inverter_KACO_new_energy_blueplanet_100_NX3_M8_IEC_5.0.3.3-ec484f_modbusRTU.csv",
            prod_index=prod_index,
        )
        if src:
            models["blueplanet_100_NX3_M8"] = (
                "Inverter",
                "INV_Kaco_blueplanet_100_NX3_M8.csv",
                cls.load_source_csv(src),
            )

        # 3. blueplanet 125 TL3 SunSpec
        src = cls._find_source(
            repo_root,
            "INV_Kaco_blueplanet_125_TL3.csv",
            "Modbus/WPM00D3FF_SunSpec_inverter_KACO_new_energy_blueplanet_125_TL3_02.37-17d56298_modbusTCP.csv",
            prod_index=prod_index,
        )
        if src:
            models["blueplanet_125_TL3"] = (
                "Inverter",
                "INV_Kaco_blueplanet_125_TL3.csv",
                cls.load_source_csv(src),
            )

        # 4. blueplanet 50.0 TL3 SunSpec
        src = cls._find_source(
            repo_root,
            "INV_Kaco_GOUSSARD_SunSpec_inverter_KACO_new_energy_blueplanet_50.0_TL3_WM_V5.24_modbusTCP.csv",
            "Modbus/GOUSSARD_SunSpec_inverter_KACO_new_energy_blueplanet_50.0_TL3_WM_V5.24_modbusTCP.csv",
            prod_index=prod_index,
        )
        if src:
            models["blueplanet_50.0_TL3"] = (
                "Inverter",
                "INV_Kaco_blueplanet_50.0_TL3.csv",
                cls.load_source_csv(src),
            )

        # 5. blueplanet 50.0 NX3 M5 SunSpec
        src = cls._find_source(
            repo_root,
            "INV_Kaco_blueplanet_50.0_NX3_M5.csv",
            "Modbus/WPM016888_SunSpec_inverter_KACO_new_energy_bp_50.0_NX3_M5_V610-03030-04__modbusRTU.csv",
            prod_index=prod_index,
        )
        if src:
            models["blueplanet_50.0_NX3_M5"] = (
                "Inverter",
                "INV_Kaco_blueplanet_50.0_NX3_M5.csv",
                cls.load_source_csv(src),
            )

        # 6. blueplanet 20.0 TL3 SunSpec
        src = cls._find_source(
            repo_root,
            "INV_Kaco_MOURLON_SunSpec_inverter_KACO_new_energy_blueplanet_20.0_TL3_V5.20_modbusTCP_1.csv",
            "Modbus/MOURLON_SunSpec_inverter_KACO_new_energy_blueplanet_20.0_TL3_V5.20_modbusTCP__1.csv",
            prod_index=prod_index,
        )
        if src:
            models["blueplanet_20.0_TL3"] = (
                "Inverter",
                "INV_Kaco_blueplanet_20.0_TL3.csv",
                cls.load_source_csv(src),
            )

        # 7. blueplanet 15.0 TL3 SunSpec
        src = cls._find_source(
            repo_root,
            "INV_Kaco_CHRISTIANS_SunSpec_inverter_KACO_new_energy_blueplanet_15.0_TL3_V5.20_modbusTCP_1.csv",
            "Modbus/CHRISTIANS_SunSpec_inverter_KACO_new_energy_blueplanet_15.0_TL3_V5.20_modbusTCP__1.csv",
            prod_index=prod_index,
        )
        if src:
            models["blueplanet_15.0_TL3"] = (
                "Inverter",
                "INV_Kaco_blueplanet_15.0_TL3.csv",
                cls.load_source_csv(src),
            )

        # 8. blueplanet NX1 Residential Inverter
        src = cls._find_source(
            repo_root,
            "INV_Kaco_NX1.csv",
            "Modbus/KACO_NX1.csv",
            prod_index=prod_index,
        )
        if src:
            models["blueplanet_NX1"] = (
                "Inverter",
                "INV_Kaco_blueplanet_NX1.csv",
                cls.load_source_csv(src),
            )

        # 9. blueplanet NX3 Commercial Inverter
        src = cls._find_source(
            repo_root,
            "INV_Kaco_NX1-NX3_ModbusRTU.csv",
            "Modbus/Kaco_NX1-NX3_ModbusRTU.csv",
            prod_index=prod_index,
        )
        if src:
            models["blueplanet_NX3"] = (
                "Inverter",
                "INV_Kaco_blueplanet_NX3.csv",
                cls.load_source_csv(src),
            )

        # 10. Powador 60.0 TL3
        src = cls._find_source(
            repo_root,
            "INV_Kaco_CHRISTIAENS_SunSpec_inverter_KACO_new_energy_Powador_60.0_TL3_V3.52_modbusTCP.csv",
            "Modbus/CHRISTIAENS_SunSpec_inverter_KACO_new_energy_Powador_60.0_TL3_V3.52_modbusTCP.csv",
            prod_index=prod_index,
        )
        if src:
            models["Powador_60.0_TL3"] = (
                "Inverter",
                "INV_Kaco_Powador_60.0_TL3.csv",
                cls.load_source_csv(src),
            )

        return models
