"""
Target Definition Exporter for Autonomous Modbus Discovery.
Generates definition CSV files for WebdynSunPM.
Preserves 11-column structure, sequential 1-based indexing, decimal coefficients, and UTF-8 encoding.
"""

from __future__ import annotations

import csv
import io
import math

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    Endianness,
    ExportTarget,
    RegisterDataType,
)

SIGNED_FLOAT_TYPES = {
    RegisterDataType.S16: "I16",
    RegisterDataType.S32: "I32",
    RegisterDataType.S64: "I64",
    RegisterDataType.FLOAT32: "F32",
    RegisterDataType.FLOAT64: "F64",
}


class DefinitionExporter:
    """Compiles canonical equipment representations into target CSV formats."""

    def export(
        self,
        model: CanonicalEquipmentModel,
        target: ExportTarget = ExportTarget.WEBDYN_SUNPM,
    ) -> str:
        """
        Exports CanonicalEquipmentModel to standard 11-column CSV format.
        """
        if target != ExportTarget.WEBDYN_SUNPM:
            raise ValueError(f"Unsupported discovery export profile: {target}.")
        output = io.StringIO()
        writer = csv.writer(output, delimiter=";", lineterminator="\r\n")

        # 1. Header Row — WebdynSunPM Pillar 3 strictly requires "Modbus" in column 0.
        raw_transport = (
            model.transport.value if hasattr(model.transport, "value") else str(model.transport)
        )
        if raw_transport.lower() in (
            "modbus",
            "modbusrtu",
            "modbustcp",
            "modbus_rtu",
            "modbus_tcp",
            "sunspec",
            "sunspecrtu",
            "sunspectcp",
            "sunspec_rtu",
            "sunspec_tcp",
        ):
            transport_str = "Modbus"
        else:
            transport_str = raw_transport
        header = [
            Generator.sanitize_csv_field(transport_str),
            Generator.sanitize_csv_field(model.category or "Inverter"),
            Generator.sanitize_csv_field(model.manufacturer or "Unknown"),
            Generator.sanitize_csv_field(model.model or "Generic"),
            "",
            "",
            "",
            "",
            "",
            "",
            "",
        ]
        writer.writerow(header)

        # 2. Variable Rows
        base_names = [Generator.sanitize_csv_field(reg.name.strip()) for reg in model.registers]
        reserved_names = set(base_names)
        used_names: set[str] = set()
        next_suffix: dict[str, int] = {}

        for idx, (reg, base_name) in enumerate(
            zip(model.registers, base_names, strict=True), start=1
        ):
            # Target Data Type with Endianness formatting
            dtype_str = self._format_data_type(reg.data_type, reg.endianness)
            addr_str = str(reg.address)
            if reg.data_type == RegisterDataType.STRING:
                byte_len = max(2, reg.register_count * 2)
                addr_str = f"{reg.address}_{byte_len}"
            if reg.is_writable:
                is_cmd_tag = bool(
                    reg.canonical_sunpm_tag and reg.canonical_sunpm_tag.startswith("CMD_")
                )
                export_action = "1" if (reg.action_code == 3 or is_cmd_tag) else "2"
            else:
                export_action = {1: "9", 2: "4", 3: "8", 4: "4"}.get(reg.action_code, "4")

            # Deterministic duplicate name deduplication
            unique_name = base_name
            if unique_name in used_names:
                for suffix in range(next_suffix.get(base_name, 2), 2 * len(base_names) + 2):
                    candidate = f"{base_name}_{suffix}"
                    if candidate not in used_names and candidate not in reserved_names:
                        unique_name = candidate
                        next_suffix[base_name] = suffix + 1
                        break
                else:
                    raise ValueError(f"Unable to assign a unique name for '{base_name}'.")
            used_names.add(unique_name)

            # Tag Attribution Policy: Decision 3 confirmed blank unless 100% verified canonical
            tag_str = reg.canonical_sunpm_tag or ""

            # Preserve the target profile's decimal precision without erasing a nonzero value.
            if not (math.isfinite(reg.factor) and math.isfinite(reg.offset)):
                raise ValueError(f"Register '{reg.name}' has a non-finite coefficient.")
            coef_a_str = f"{reg.factor:.6f}"
            coef_b_str = f"{reg.offset:.6f}"
            if (reg.factor and not float(coef_a_str)) or (reg.offset and not float(coef_b_str)):
                raise ValueError(
                    f"Register '{reg.name}' exceeds WebdynSunPM coefficient precision."
                )

            row = [
                str(idx),
                str(reg.read_fc),
                Generator.sanitize_csv_field(addr_str),
                dtype_str,
                "",  # Info4
                unique_name,
                Generator.sanitize_csv_field(tag_str),
                coef_a_str,
                coef_b_str,
                Generator.sanitize_unit(reg.unit or ""),
                export_action,
            ]
            writer.writerow(row)

        csv_text = output.getvalue()
        report = Generator().validate_csv_text_detailed(csv_text, strict=True)
        if not report.is_valid:
            err_msgs = [i.message for i in report.issues if i.severity == "ERROR"]
            first_err = err_msgs[0] if err_msgs else "Invalid WebdynSunPM CSV"
            raise ValueError(f"Generated CSV failed 5-Pillar validation: {first_err}")
        return csv_text

    def _format_data_type(
        self,
        dtype: RegisterDataType,
        endianness: Endianness,
    ) -> str:
        if dtype == RegisterDataType.BITFIELD16:
            return "U16"
        if dtype == RegisterDataType.BITFIELD32:
            if endianness == Endianness.MID_BIG_ENDIAN:
                return "U32_B"
            if endianness == Endianness.LITTLE_ENDIAN:
                return "U32_W"
            if endianness == Endianness.MID_LITTLE_ENDIAN:
                return "U32_WB"
            return "U32"
        base = SIGNED_FLOAT_TYPES.get(dtype, dtype.value)
        if base in ("U16", "I16") and endianness in (
            Endianness.MID_BIG_ENDIAN,
            Endianness.MID_LITTLE_ENDIAN,
        ):
            return f"{base}_B"
        if base in ("U32", "I32", "F32", "U64", "I64", "F64"):
            if endianness == Endianness.MID_BIG_ENDIAN:
                return f"{base}_B"
            if endianness == Endianness.LITTLE_ENDIAN:
                return f"{base}_W"
            if endianness == Endianness.MID_LITTLE_ENDIAN:
                return f"{base}_WB"
        return base
