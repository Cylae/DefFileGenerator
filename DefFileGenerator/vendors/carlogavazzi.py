"""
Apollo-Standard Master Definition Engine for Carlo Gavazzi Energy Meters & Power Analyzers.

Official Documentation Sources:
  1. EM210_MV: EM210_MV - CP Ver.1 Rev.4 - 20220826.pdf
  2. EM210: em210-modbus-table.pdf & CarloGavazzi_EM210.ini
  3. EM530 & EM540: EM530-EM540 COMMUNICATION PROTOCOL Rev. 1.3 (June 03rd, 2021) & CarloGavazzi_EM530_test.csv
  4. EM111, EM112, ET112: EM100 Series Communication Protocol (em111_em112_et112_cp.pdf)
  5. EM330, EM340, ET330, ET340: EM300 Series Communication Protocol (em330_em340_et330_et340_cp.pdf)
  6. EM21: EM21 COMMUNICATION PROTOCOL V1r2 2010 (EM21 COMMUNICATION PROTOCOL_V1r2 2010.pdf)
  7. EM271: EM271 CP V0R0 ENG (EM271 CP V0R0 ENG.PDF)
  8. WM15: WM15-modbus_registers-V1-1-20192510.pdf
  9. WM20: WM20-modbus_registers.pdf
  10. WM50: wm50_modbus_registers.pdf

Strictly enforces:
  - Pillar 1: Strict UTF-8 without BOM.
  - Pillar 2: Strict CRLF (\\r\\n) line endings.
  - Pillar 3: Exact 11-column semicolon CSV schema with standard Webdyn header.
  - Pillar 4: Monotonic sequential 1..N row indexing.
  - Pillar 5: Valid Webdyn data types (I16, U16, I32, I32_W, U32, I64, U64, FLOAT)
             and unique canonical SunPM tags (P_AC, Q_AC, S_AC, FREQ, PF, E_TOT, etc.).
"""

from __future__ import annotations

from collections.abc import Sequence
from pathlib import Path

from DefFileGenerator.io_utils import atomic_copy_file
from DefFileGenerator.vendors._base import (
    BaseVendorDefinitionsEngine,
)
from DefFileGenerator.vendors._base import (
    ModbusRegisterDef as ModbusRegisterDef,
)


class CarloGavazziDefinitionsEngine(BaseVendorDefinitionsEngine):
    """Master engine for compiling certified Carlo Gavazzi energy meter definitions."""

    MANUFACTURER: str = "CarloGavazzi"
    DEVICE_TYPE: str = "Meter"

    @classmethod
    def format_header(cls, model: str) -> str:
        """Format the 11-column header for a Webdyn Modbus definition file."""
        return f"{cls.PROTOCOL};{cls.DEVICE_TYPE};{cls.MANUFACTURER};{model};;;;;;;"

    @classmethod
    def write_definition_file(
        cls,
        output_path: Path,
        model: str,
        registers: Sequence[ModbusRegisterDef],
    ) -> None:
        """Write a definition file strictly adhering to the 5 Webdyn Pillars."""
        lines = [cls.format_header(model)]
        for idx, reg in enumerate(registers, 1):
            lines.append(cls.format_row(idx, reg))
        cls._write_lines(output_path, lines)

    _DATA_CACHE: dict[str, list[dict[str, str]]] | None = None

    @classmethod
    def _load_registers(cls, key: str) -> list[ModbusRegisterDef]:
        if cls._DATA_CACHE is None:
            import importlib.resources
            import json

            raw = (
                importlib.resources.files(__package__ or "DefFileGenerator.vendors")
                .joinpath("data/carlogavazzi.json")
                .read_text(encoding="utf-8")
            )
            cls._DATA_CACHE = json.loads(raw)
        return [ModbusRegisterDef(**row) for row in cls._DATA_CACHE[key]]

    @classmethod
    def get_em210_registers(cls, is_mv: bool = False) -> list[ModbusRegisterDef]:
        return cls._load_registers("get_em210_registers")

    @classmethod
    def get_em500_registers(cls) -> list[ModbusRegisterDef]:
        return cls._load_registers("get_em500_registers")

    @classmethod
    def get_em100_registers(cls, model: str) -> list[ModbusRegisterDef]:
        return cls._load_registers("get_em100_registers")

    @classmethod
    def get_em300_registers(cls) -> list[ModbusRegisterDef]:
        return cls._load_registers("get_em300_registers")

    @classmethod
    def get_em21_registers(cls) -> list[ModbusRegisterDef]:
        return cls._load_registers("get_em21_registers")

    @classmethod
    def get_em271_registers(cls) -> list[ModbusRegisterDef]:
        return cls._load_registers("get_em271_registers")

    @classmethod
    def get_wm15_registers(cls) -> list[ModbusRegisterDef]:
        return cls._load_registers("get_wm15_registers")

    @classmethod
    def get_wm20_wm50_registers(cls, model: str) -> list[ModbusRegisterDef]:
        return cls._load_registers("get_wm20_wm50_registers")

    @classmethod
    def get_em24_registers(cls) -> list[ModbusRegisterDef]:
        return cls._load_registers("get_em24_registers")

    @classmethod
    def get_model_definitions(
        cls, repo_root: Path | None = None
    ) -> dict[str, list[ModbusRegisterDef]]:
        """Return all certified Carlo Gavazzi models mapped to their register definitions."""
        return {
            "EM210_MV": cls.get_em210_registers(is_mv=True),
            "EM210": cls.get_em210_registers(is_mv=False),
            "EM24": cls.get_em24_registers(),
            "EM530": cls.get_em500_registers(),
            "EM540": cls.get_em500_registers(),
            "EM111": cls.get_em100_registers("EM111"),
            "EM112": cls.get_em100_registers("EM112"),
            "ET112": cls.get_em100_registers("ET112"),
            "EM330": cls.get_em300_registers(),
            "EM340": cls.get_em300_registers(),
            "ET330": cls.get_em300_registers(),
            "ET340": cls.get_em300_registers(),
            "EM21": cls.get_em21_registers(),
            "EM271": cls.get_em271_registers(),
            "WM15": cls.get_wm15_registers(),
            "WM20": cls.get_wm20_wm50_registers("WM20"),
            "WM30": cls.get_wm20_wm50_registers("WM30"),
            "WM40": cls.get_wm20_wm50_registers("WM40"),
            "WM50": cls.get_wm20_wm50_registers("WM50"),
        }

    @classmethod
    def generate_all(cls, repo_root: Path, output_root: Path | None = None) -> dict[str, Path]:
        """
        Generate and synchronize all Carlo Gavazzi definitions across the repository.
        Returns a mapping of model name to generated production file path.
        """
        models = cls.get_model_definitions()
        output_paths: dict[str, Path] = {}
        out_root = output_root if output_root is not None else repo_root

        prod_dir = out_root / "production"
        def_dir = out_root / "Definitions"
        cg_def_dir = out_root / "Definitions" / "CarloGavazzi"
        gen_dir = out_root / "generated_definitions"
        tag_dir = out_root / "tagged_definitions"

        target_dirs = [prod_dir, def_dir, cg_def_dir, gen_dir, tag_dir]
        for d in target_dirs:
            d.mkdir(parents=True, exist_ok=True)

        for model, regs in models.items():
            filename = f"MET_CarloGavazzi_{model}.csv"
            prod_file = prod_dir / filename
            cls.write_definition_file(prod_file, model, regs)
            output_paths[model] = prod_file

            # Mirror to target synchronization directories
            for target_dir in [cg_def_dir, def_dir, gen_dir, tag_dir]:
                atomic_copy_file(prod_file, target_dir / filename)

        return output_paths
