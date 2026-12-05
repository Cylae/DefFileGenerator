"""
Modbus Semantic Normalizer for Autonomous Modbus Discovery.
Transforms raw extracted document tables into typed CanonicalEquipmentModel instances.
Handles radix parsing, 0-based vs 1-based conventions, data types, word order, and SunPM tags.
"""

from __future__ import annotations

import logging
import math
import re

from DefFileGenerator.discovery.document_extractor import ExtractedTable, disambiguate_ocr_token
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    CanonicalRegisterRecord,
    Endianness,
    IdentityCandidate,
    ProtocolTransport,
    ProvenanceRecord,
    RegisterDataType,
    RegisterSpace,
)
from DefFileGenerator.knowledge_miner import infer_sunpm_tag, is_canonical_sunpm_tag

logger = logging.getLogger(__name__)

TYPE_MAP: dict[str, tuple[RegisterDataType, Endianness, int]] = {
    "u16": (RegisterDataType.U16, Endianness.BIG_ENDIAN, 1),
    "uint16": (RegisterDataType.U16, Endianness.BIG_ENDIAN, 1),
    "s16": (RegisterDataType.S16, Endianness.BIG_ENDIAN, 1),
    "int16": (RegisterDataType.S16, Endianness.BIG_ENDIAN, 1),
    "i16": (RegisterDataType.S16, Endianness.BIG_ENDIAN, 1),
    "u32": (RegisterDataType.U32, Endianness.BIG_ENDIAN, 2),
    "uint32": (RegisterDataType.U32, Endianness.BIG_ENDIAN, 2),
    "s32": (RegisterDataType.S32, Endianness.BIG_ENDIAN, 2),
    "int32": (RegisterDataType.S32, Endianness.BIG_ENDIAN, 2),
    "i32": (RegisterDataType.S32, Endianness.BIG_ENDIAN, 2),
    "i32_w": (RegisterDataType.S32, Endianness.LITTLE_ENDIAN, 2),
    "i64": (RegisterDataType.S64, Endianness.BIG_ENDIAN, 4),
    "s64": (RegisterDataType.S64, Endianness.BIG_ENDIAN, 4),
    "int64": (RegisterDataType.S64, Endianness.BIG_ENDIAN, 4),
    "u32_w": (RegisterDataType.U32, Endianness.LITTLE_ENDIAN, 2),
    "s32_w": (RegisterDataType.S32, Endianness.LITTLE_ENDIAN, 2),
    "float32": (RegisterDataType.FLOAT32, Endianness.BIG_ENDIAN, 2),
    "float": (RegisterDataType.FLOAT32, Endianness.BIG_ENDIAN, 2),
    "float32_w": (RegisterDataType.FLOAT32, Endianness.LITTLE_ENDIAN, 2),
    "f32": (RegisterDataType.FLOAT32, Endianness.BIG_ENDIAN, 2),
    "f32_w": (RegisterDataType.FLOAT32, Endianness.LITTLE_ENDIAN, 2),
    "f64": (RegisterDataType.FLOAT64, Endianness.BIG_ENDIAN, 4),
    "float64": (RegisterDataType.FLOAT64, Endianness.BIG_ENDIAN, 4),
    "double": (RegisterDataType.FLOAT64, Endianness.BIG_ENDIAN, 4),
    "u64": (RegisterDataType.U64, Endianness.BIG_ENDIAN, 4),
    "uint64": (RegisterDataType.U64, Endianness.BIG_ENDIAN, 4),
    "string": (RegisterDataType.STRING, Endianness.BIG_ENDIAN, 1),
    "bitfield16": (RegisterDataType.BITFIELD16, Endianness.BIG_ENDIAN, 1),
    "bitfield32": (RegisterDataType.BITFIELD32, Endianness.BIG_ENDIAN, 2),
}


REGISTER_SPACES = {
    1: RegisterSpace.COIL,
    2: RegisterSpace.DISCRETE_INPUT,
    3: RegisterSpace.HOLDING_REGISTER,
    4: RegisterSpace.INPUT_REGISTER,
}
PROTOCOL_ADDRESS_HEADERS = {"offset", "pdu address", "protocol address", "address (0-based)"}


class RegisterNormalizer:
    """Normalizes raw extracted tables into canonical Modbus equipment definitions."""

    def __init__(self, tag_attribution_strict: bool = True) -> None:
        self.tag_attribution_strict = tag_attribution_strict

    def normalize(
        self,
        tables: list[ExtractedTable],
        identity: IdentityCandidate,
        document_sha256: str = "",
        document_title: str = "",
    ) -> CanonicalEquipmentModel:
        """
        Processes extracted tables into a single CanonicalEquipmentModel.
        """
        canonical_model = CanonicalEquipmentModel(
            manufacturer=identity.manufacturer,
            model=identity.exact_model,
            hardware_revisions=[identity.hardware_revision] if identity.hardware_revision else [],
            supported_firmwares=[identity.firmware_version] if identity.firmware_version else [],
            transport=ProtocolTransport.MODBUS_RTU,
            category="Inverter",
            registers=[],
        )

        seen_addresses: dict[tuple[int, int], CanonicalRegisterRecord] = {}
        seen_tags: set[str] = set()

        for table in tables:
            headers = [h.strip().lower() for h in table.headers]
            addr_col = self._find_column(
                headers,
                [
                    "address",
                    "adresse",
                    "reg",
                    "register",
                    "modbus address",
                    "offset",
                    "register address",
                ],
            )
            name_col = self._find_column(
                headers,
                [
                    "name",
                    "nom",
                    "parameter",
                    "paramètre",
                    "description",
                    "signal",
                    "point name",
                    "variable",
                ],
            )
            type_col = self._find_column(headers, ["type", "data type", "datatype", "format"])
            scale_col = self._find_column(
                headers,
                ["scale", "gain", "ratio", "factor", "facteur", "coeff", "multiplier", "divisor"],
            )
            unit_col = self._find_column(headers, ["unit", "unité", "units"])
            action_col = self._find_column(headers, ["action", "r/w", "access", "rw", "read/write"])
            fc_col = next(
                (
                    index
                    for index, header in enumerate(headers)
                    if header in {"fc", "read fc", "function code", "read function code"}
                ),
                None,
            )

            if addr_col is None or name_col is None:
                # If cannot identify address/name columns, record as unresolved table
                canonical_model.unresolved_rows.append(
                    {"table": table.model_dump(), "reason": "Missing address or name column"}
                )
                continue

            protocol_address = headers[addr_col] in PROTOCOL_ADDRESS_HEADERS
            scale_header = headers[scale_col] if scale_col is not None else ""
            for row in table.rows:
                if len(row) <= max(addr_col, name_col):
                    canonical_model.unresolved_rows.append(
                        {"row": row, "reason": "Missing address or name cell"}
                    )
                    continue

                raw_addr = row[addr_col].strip()
                raw_name = row[name_col].strip()
                if not raw_addr or not raw_name:
                    canonical_model.unresolved_rows.append(
                        {"row": row, "reason": "Empty address or name cell"}
                    )
                    continue

                # Ignore section dividers or repeated header rows
                if raw_addr.lower() in (
                    "address",
                    "adresse",
                    "reg",
                    "register",
                ) or raw_name.lower() in ("name", "description", "parameter"):
                    continue

                # 1. Address Parsing and Disambiguation
                cleaned_addr_str = (
                    disambiguate_ocr_token(raw_addr, is_address=True) if table.is_ocr else raw_addr
                )
                parsed_addr, addr_base_prov = self._parse_address(
                    cleaned_addr_str, protocol_address=protocol_address
                )
                if parsed_addr is None or parsed_addr < 0 or parsed_addr > 65535:
                    canonical_model.unresolved_rows.append(
                        {"row": row, "reason": f"Invalid address '{raw_addr}'"}
                    )
                    continue

                # 2. Type & Endianness Parsing
                raw_type = (
                    row[type_col].strip() if type_col is not None and len(row) > type_col else ""
                )
                parsed_type = self._parse_type(raw_type)
                if parsed_type is None:
                    canonical_model.unresolved_rows.append(
                        {"row": row, "reason": f"Unresolved register type '{raw_type}'"}
                    )
                    continue
                dtype, endianness, reg_count = parsed_type

                # 3. Scaling / Factor & Unit Parsing
                raw_scale = (
                    row[scale_col].strip()
                    if scale_col is not None and len(row) > scale_col
                    else "1"
                )
                scaling = self._parse_scaling(raw_scale, scale_header)
                if scaling is None:
                    canonical_model.unresolved_rows.append(
                        {"row": row, "reason": f"Unresolved register scaling '{raw_scale}'"}
                    )
                    continue
                factor, offset = scaling
                unit = row[unit_col].strip() if unit_col is not None and len(row) > unit_col else ""

                # 4. Action & Function Code
                read_fc = 3
                if fc_col is not None:
                    raw_fc = row[fc_col].strip() if len(row) > fc_col else ""
                    if not re.fullmatch(r"0?[1-4]", raw_fc):
                        canonical_model.unresolved_rows.append(
                            {"row": row, "reason": f"Unresolved read function code '{raw_fc}'"}
                        )
                        continue
                    read_fc = int(raw_fc)
                raw_action = (
                    row[action_col].strip()
                    if action_col is not None and len(row) > action_col
                    else "R"
                )
                is_writable = any(w in raw_action.lower() for w in ("w", "write", "r/w", "rw"))
                action_code = self._determine_action_code(raw_name, is_writable)

                # 5. SunPM Tag Attribution (Decision 3: strict canonical only or blank, unique per file)
                sunpm_tag: str | None = None
                inferred = infer_sunpm_tag(raw_name, equipment_type=canonical_model.category)
                if inferred and is_canonical_sunpm_tag(inferred) and inferred not in seen_tags:
                    sunpm_tag = inferred
                    seen_tags.add(inferred)

                provenance = ProvenanceRecord(
                    document_sha256=document_sha256,
                    document_title=document_title or "Extracted Manual",
                    page_number=table.page_number,
                    table_index=table.table_index,
                    sheet_name=table.sheet_name,
                    raw_text_snippet=f"{raw_addr} | {raw_name} | {raw_type}",
                    extraction_confidence=table.confidence,
                )

                reg_record = CanonicalRegisterRecord(
                    id=f"REG_{read_fc}_{parsed_addr}_{dtype.value}",
                    name=raw_name,
                    address=parsed_addr,
                    address_base_provenance=addr_base_prov,
                    register_space=REGISTER_SPACES[read_fc],
                    read_fc=read_fc,
                    write_fc=16 if is_writable else None,
                    data_type=dtype,
                    register_count=reg_count,
                    endianness=endianness,
                    factor=factor,
                    offset=offset,
                    unit=unit,
                    canonical_sunpm_tag=sunpm_tag,
                    action_code=action_code,
                    is_writable=is_writable,
                    provenance=provenance,
                )

                # Deduplicate by address
                key = (read_fc, parsed_addr)
                previous = seen_addresses.get(key)
                if previous is None:
                    seen_addresses[key] = reg_record
                    canonical_model.registers.append(reg_record)
                elif previous.model_dump(exclude={"provenance"}) != reg_record.model_dump(
                    exclude={"provenance"}
                ):
                    canonical_model.unresolved_rows.append(
                        {"row": row, "reason": f"Conflicting records at address {parsed_addr}"}
                    )

        # Sort registers by address ascending
        canonical_model.registers.sort(key=lambda r: r.address)
        canonical_model.total_registers = len(canonical_model.registers)

        return canonical_model

    def _find_column(self, headers: list[str], candidates: list[str]) -> int | None:
        for idx, h in enumerate(headers):
            for cand in candidates:
                if cand in h:
                    return idx
        return None

    def _parse_address(
        self, addr_str: str, *, protocol_address: bool = False
    ) -> tuple[int | None, str]:
        addr_clean = addr_str.strip()
        # Check hex notation (0x... or ...H)
        hex_match = re.match(
            r"^(?:0x([0-9a-fA-F]{1,4})|([0-9a-fA-F]{1,4})h)$", addr_clean, re.IGNORECASE
        )
        if hex_match:
            hex_val = hex_match.group(1) or hex_match.group(2)
            try:
                return int(hex_val, 16), "hex_radix"
            except ValueError:
                return None, "invalid"

        # Check numeric
        if not re.fullmatch(r"[0-9]{1,10}", addr_clean):
            return None, "invalid"

        val = int(addr_clean)
        if not protocol_address and 30001 <= val <= 49999:
            return None, "ambiguous_plc_reference"
        return val, "explicit_protocol_address" if protocol_address else "manual_address_convention"

    def _parse_type(self, raw_type: str) -> tuple[RegisterDataType, Endianness, int] | None:
        return TYPE_MAP.get(raw_type.lower().strip())

    def _parse_scaling(self, raw_scale: str, header: str) -> tuple[float, float] | None:
        clean = raw_scale.strip().replace(",", ".")
        try:
            if "/" in clean:
                numerator, denominator = map(float, clean.split("/"))
                if not math.isfinite(numerator) or not math.isfinite(denominator):
                    return None
                value = numerator / denominator
            else:
                value = float(clean)
                if header == "divisor":
                    value = 1.0 / value
                elif header in {"scale", "scaling", "gain", "ratio"} and abs(value) > 1:
                    return None
        except (ValueError, ZeroDivisionError):
            return None
        if not math.isfinite(value):
            return None
        return value, 0.0

    def _determine_action_code(self, name: str, is_writable: bool) -> int:
        n_low = name.lower()
        if any(a in n_low for a in ("alarm", "fault", "error", "warning", "défaut")):
            return 1
        if any(e in n_low for e in ("status", "state", "event", "statut", "mode")):
            return 2
        if is_writable or any(
            p in n_low for p in ("setpoint", "setting", "limit", "param", "consigne")
        ):
            return 3
        return 4
