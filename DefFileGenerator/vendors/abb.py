"""
Apollo-Standard Master Definition Engine for ABB / Fimer Inverters, Meters & Chargers.

Official Documentation Sources:
  1. PVS-100/120: SUNSPEC_PVS-100_120_PICS_Rev_005.xlsx (SunSpec Models 1, 103, 160)
  2. PVS-175: SUNSPEC_PVS-175_PICS_Rev_003.xlsx (SunSpec Models 1, 103, 160)
  3. PVS-50/60: SUNSPEC_PVS-50_60_PICS_Rev_3.xlsx (SunSpec Models 1, 103, 160)
  4. PVS-10..33: SUNSPEC_PVS-10_12.5_15_20_30_33_PICS_Rev_001.xlsx (SunSpec Models 1, 103, 160)
  5. PVS800-57B: PVS800-57B - Manuel firmware(table modbus).pdf & ABB_PVS800.csv (1,053 registers)
  6. TRIO-20.0/27.6: Modbus_RTU_register_map_for_TRIO-20.0(27.6)-TL-OUTD_Revision_1.6.pdf (89 registers)
  7. TRIO-50.0: ABB_TRIO-50.0-TM-OUTD_SunSpec_RTU_PICS.xlsx (956 registers)
  8. PRO-33.0-TL: EN_PRO-33.0-TL_Service_Menu_Guide_C_A4.pdf (62 registers)
  9. PVI-110/275: Modbus_RTU_Aurora_Grid_Interface_V1.8.pdf (441 registers)
  10. PVI-50/60: INV_ABB_PVI50-60.csv (104 registers)
  11. ULTRA Module: Ultra - ModBus RTU revELV33.pdf (57 registers)
  12. B21/B23/B24: 2CMC485003M0201_Ctemp_en_B23_B24_User_Manual.pdf (137 registers)
  13. M2M: M2M memory map.pdf & M2M ETHERNET Manual.pdf (126 registers)
  14. M4M: M4M Modbus map - v.1.3N.xlsx & M4M 20_User_Manual.pdf (298 registers)
  15. Terra AC: ABB_Terra_AC_Charger_ModbusCommunication_v1.7.pdf (20 registers)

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
    BaseProductionVendorEngine,
)
from DefFileGenerator.vendors._base import (
    ModbusRegisterDef as ModbusRegisterDef,
)


class AbbDefinitionsEngine(BaseProductionVendorEngine):
    """Master engine for compiling certified ABB & Fimer equipment definitions."""

    MANUFACTURER: str = "ABB"
    NETWORK_SHARE_SUBDIR: str = "PowerOne"

    @classmethod
    def get_model_definitions(
        cls, repo_root: Path
    ) -> dict[str, tuple[str, str, list[ModbusRegisterDef]]]:
        """
        Return certified ABB model definitions mapped to (Category, Filename, Registers).
        Loads from curated source definitions and standardizes models.
        """
        from DefFileGenerator.range_consolidator import resolve_consolidated_source

        models: dict[str, tuple[str, str, list[ModbusRegisterDef]]] = {}

        direct_specs = [
            (
                "PVS-100_120",
                "Inverter",
                "INV_ABB_PVS-100_120.csv",
                "INV_ABB_PVS-100_120_PVS1xx_TCP_PICS.csv",
            ),
            (
                "PVS-175",
                "Inverter",
                "INV_ABB_PVS-175.csv",
                "OTH_ABB_SUNSPEC_PVS-175_PICS_Rev_003.csv",
            ),
            (
                "PVS-50_60",
                "Inverter",
                "INV_ABB_PVS-50_60.csv",
                "OTH_ABB_SUNSPEC_PVS-50_60_PICS_Rev_3.csv",
            ),
            (
                "PVS-10_12.5_15_20_30_33",
                "Inverter",
                "INV_ABB_PVS-10_12.5_15_20_30_33.csv",
                "OTH_ABB_SUNSPEC_PVS-10_12.5_15_20_30_33_PICS_Rev_001.csv",
            ),
            ("PVS800-57B", "Inverter", "INV_ABB_PVS800-57B.csv", "INV_ABB_PVS800-57B.csv"),
            (
                "TRIO_20.0-27.6_TL_OUTD",
                "Inverter",
                "INV_ABB_TRIO_20.0-27.6_TL_OUTD.csv",
                "INV_ABB_TRIO_20.0-27.6_TL_OUTD.csv",
            ),
            (
                "TRIO-50.0-TM-OUTD",
                "Inverter",
                "INV_ABB_TRIO-50.0-TM-OUTD.csv",
                "INV_ABB_TRIO-50.0-TM-OUTD_SunSpec_RTU_PICS.csv",
            ),
            ("PRO-33.0-TL", "Inverter", "INV_ABB_PRO-33.0-TL.csv", "INV_ABB_Modbus_PRO_33.csv"),
            ("PVI-110_275", "Inverter", "INV_ABB_PVI-110_275.csv", "INV_ABB_PVI110-275.csv"),
            ("PVI-50_60", "Inverter", "INV_ABB_PVI-50_60.csv", "INV_ABB_PVI50-60.csv"),
            (
                "ULTRA_Inverter_Module",
                "Inverter",
                "INV_ABB_ULTRA_Inverter_Module.csv",
                "INV_ABB_Ultra_Inverter_Module.csv",
            ),
            ("B21_B23_B24", "Meter", "MET_ABB_B21_B23_B24.csv", "MET_ABB_B21_B23_B24.csv"),
            ("M2M", "Meter", "MET_ABB_M2M.csv", "MET_ABB_M2M_Meter.csv"),
            ("M4M", "Meter", "MET_ABB_M4M.csv", "MET_ABB_M4M_NetworkAnalyzer.csv"),
            (
                "Terra_AC_Charger",
                "Other",
                "OTH_ABB_Terra_AC_Charger.csv",
                "OTH_ABB_Terra_AC_Charger.csv",
            ),
        ]
        for model_key, cat, out_name, src_name in direct_specs:
            src_path = resolve_consolidated_source(repo_root, src_name)
            if src_path and src_path.exists():
                models[model_key] = (cat, out_name, cls.load_source_csv(src_path))

        # 16. PVS-30-TL SunSpec Inverter
        src_pvs30 = cls._find_source(
            repo_root,
            "INV_ABB_PVS-30-TL.csv",
            "Sunspec/Fichiers PM/Gamme PVS 30/LM1_SunSpec_inverter_FIMER_PVS-30-TL_2117E_modbusTCP.csv",
        )
        if src_pvs30:
            models["PVS-30-TL"] = (
                "Inverter",
                "INV_ABB_PVS-30-TL.csv",
                cls.load_source_csv(src_pvs30),
            )

        # 17. AURORA Central Inverter
        src_aurora = cls._find_source(
            repo_root,
            "INV_ABB_AURORA_CENTRAL.csv",
            "Modbus/Central/INV_ABB_AURORA_CENTRAL_TEST.csv",
        )
        if src_aurora:
            models["AURORA_Central"] = (
                "Inverter",
                "INV_ABB_AURORA_CENTRAL.csv",
                cls.load_source_csv(src_aurora),
            )

        # 18. PVI-10.0 / 12.5 String Inverter
        src_pvi10 = cls._find_source(
            repo_root,
            "INV_ABB_PVI-10.0_12.5.csv",
            "Modbus/Fichiers PM/Gamme PVI/10.0 et 12.5 ABB_PVIMODBUS.csv",
        )
        if src_pvi10:
            models["PVI-10.0_12.5"] = (
                "Inverter",
                "INV_ABB_PVI-10.0_12.5.csv",
                cls.load_source_csv(src_pvi10),
            )

        return models

    @classmethod
    def generate_all(cls, repo_root: Path, output_root: Path | None = None) -> dict[str, Path]:
        """
        Generate and synchronize all certified ABB definitions across the repository.
        Returns a mapping of model name to generated production file path.
        """
        models = cls.get_model_definitions(repo_root)
        output_paths: dict[str, Path] = {}
        out_root = output_root if output_root is not None else repo_root

        prod_dir = out_root / "production"
        def_dir = out_root / "Definitions"
        abb_def_dir = out_root / "Definitions" / "ABB"
        gen_dir = out_root / "generated_definitions"
        tag_dir = out_root / "tagged_definitions"

        target_dirs = [prod_dir, def_dir, abb_def_dir, gen_dir, tag_dir]
        for d in target_dirs:
            d.mkdir(parents=True, exist_ok=True)

        for model, (cat, filename, regs) in models.items():
            prod_file = prod_dir / filename
            cls.write_definition_file(prod_file, cat, model, regs)
            output_paths[model] = prod_file

            # Mirror to target synchronization directories
            for target_dir in [abb_def_dir, def_dir, gen_dir, tag_dir]:
                mirror_file = target_dir / filename
                mirror_file.write_bytes(prod_file.read_bytes())

        return output_paths
