"""
Modbus Semantic Normalizer for Autonomous Modbus Discovery.
Transforms raw extracted document tables into typed CanonicalEquipmentModel instances.
Handles radix parsing, 0-based vs 1-based conventions, data types, word order, and SunPM tags.
"""

from __future__ import annotations

import logging
import math
import re

from DefFileGenerator.core.protocol_intel import canonicalize_unit, parse_scaling_expression
from DefFileGenerator.def_gen import Generator
from DefFileGenerator.discovery.document_extractor import ExtractedTable, disambiguate_ocr_token
from DefFileGenerator.discovery.metadata_detector import DocumentMetadata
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
    "uint16_t": (RegisterDataType.U16, Endianness.BIG_ENDIAN, 1),
    "unsigned short": (RegisterDataType.U16, Endianness.BIG_ENDIAN, 1),
    "word": (RegisterDataType.U16, Endianness.BIG_ENDIAN, 1),
    "s16": (RegisterDataType.S16, Endianness.BIG_ENDIAN, 1),
    "int16": (RegisterDataType.S16, Endianness.BIG_ENDIAN, 1),
    "int16_t": (RegisterDataType.S16, Endianness.BIG_ENDIAN, 1),
    "i16": (RegisterDataType.S16, Endianness.BIG_ENDIAN, 1),
    "signed short": (RegisterDataType.S16, Endianness.BIG_ENDIAN, 1),
    "u32": (RegisterDataType.U32, Endianness.BIG_ENDIAN, 2),
    "uint32": (RegisterDataType.U32, Endianness.BIG_ENDIAN, 2),
    "uint32_t": (RegisterDataType.U32, Endianness.BIG_ENDIAN, 2),
    "unsigned int": (RegisterDataType.U32, Endianness.BIG_ENDIAN, 2),
    "dword": (RegisterDataType.U32, Endianness.BIG_ENDIAN, 2),
    "s32": (RegisterDataType.S32, Endianness.BIG_ENDIAN, 2),
    "int32": (RegisterDataType.S32, Endianness.BIG_ENDIAN, 2),
    "int32_t": (RegisterDataType.S32, Endianness.BIG_ENDIAN, 2),
    "i32": (RegisterDataType.S32, Endianness.BIG_ENDIAN, 2),
    "signed int": (RegisterDataType.S32, Endianness.BIG_ENDIAN, 2),
    "i32_w": (RegisterDataType.S32, Endianness.LITTLE_ENDIAN, 2),
    "s32_le": (RegisterDataType.S32, Endianness.LITTLE_ENDIAN, 2),
    "i32_le": (RegisterDataType.S32, Endianness.LITTLE_ENDIAN, 2),
    "i64": (RegisterDataType.S64, Endianness.BIG_ENDIAN, 4),
    "s64": (RegisterDataType.S64, Endianness.BIG_ENDIAN, 4),
    "int64": (RegisterDataType.S64, Endianness.BIG_ENDIAN, 4),
    "int64_t": (RegisterDataType.S64, Endianness.BIG_ENDIAN, 4),
    "u32_w": (RegisterDataType.U32, Endianness.LITTLE_ENDIAN, 2),
    "u32_le": (RegisterDataType.U32, Endianness.LITTLE_ENDIAN, 2),
    "s32_w": (RegisterDataType.S32, Endianness.LITTLE_ENDIAN, 2),
    "float32": (RegisterDataType.FLOAT32, Endianness.BIG_ENDIAN, 2),
    "float32_be": (RegisterDataType.FLOAT32, Endianness.BIG_ENDIAN, 2),
    "float": (RegisterDataType.FLOAT32, Endianness.BIG_ENDIAN, 2),
    "fp32": (RegisterDataType.FLOAT32, Endianness.BIG_ENDIAN, 2),
    "ieee754": (RegisterDataType.FLOAT32, Endianness.BIG_ENDIAN, 2),
    "float32_w": (RegisterDataType.FLOAT32, Endianness.LITTLE_ENDIAN, 2),
    "float32_le": (RegisterDataType.FLOAT32, Endianness.LITTLE_ENDIAN, 2),
    "f32": (RegisterDataType.FLOAT32, Endianness.BIG_ENDIAN, 2),
    "f32_w": (RegisterDataType.FLOAT32, Endianness.LITTLE_ENDIAN, 2),
    "f32_le": (RegisterDataType.FLOAT32, Endianness.LITTLE_ENDIAN, 2),
    "f64": (RegisterDataType.FLOAT64, Endianness.BIG_ENDIAN, 4),
    "float64": (RegisterDataType.FLOAT64, Endianness.BIG_ENDIAN, 4),
    "double": (RegisterDataType.FLOAT64, Endianness.BIG_ENDIAN, 4),
    "u64": (RegisterDataType.U64, Endianness.BIG_ENDIAN, 4),
    "uint64": (RegisterDataType.U64, Endianness.BIG_ENDIAN, 4),
    "uint64_t": (RegisterDataType.U64, Endianness.BIG_ENDIAN, 4),
    "string": (RegisterDataType.STRING, Endianness.BIG_ENDIAN, 1),
    "str": (RegisterDataType.STRING, Endianness.BIG_ENDIAN, 1),
    "char": (RegisterDataType.STRING, Endianness.BIG_ENDIAN, 1),
    "ascii": (RegisterDataType.STRING, Endianness.BIG_ENDIAN, 1),
    "utf8": (RegisterDataType.STRING, Endianness.BIG_ENDIAN, 1),
    "bitfield16": (RegisterDataType.BITFIELD16, Endianness.BIG_ENDIAN, 1),
    "bit16": (RegisterDataType.BITFIELD16, Endianness.BIG_ENDIAN, 1),
    "bit": (RegisterDataType.BITFIELD16, Endianness.BIG_ENDIAN, 1),
    "bool": (RegisterDataType.BITFIELD16, Endianness.BIG_ENDIAN, 1),
    "boolean": (RegisterDataType.BITFIELD16, Endianness.BIG_ENDIAN, 1),
    "bitfield32": (RegisterDataType.BITFIELD32, Endianness.BIG_ENDIAN, 2),
    "bit32": (RegisterDataType.BITFIELD32, Endianness.BIG_ENDIAN, 2),
}

UNIT_NORMALIZATION_MAP: dict[str, str] = {
    "℃": "°C",
    "℉": "°F",
    "kwh": "kWh",
    "kw": "kW",
    "kvar": "kvar",
    "kvarh": "kvarh",
    "kva": "kVA",
    "hz": "Hz",
    "v": "V",
    "a": "A",
    "w": "W",
    "wh": "Wh",
    "mwh": "MWh",
    "mw": "MW",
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
        metadata: DocumentMetadata | None = None,
    ) -> CanonicalEquipmentModel:
        """
        Processes extracted tables into a single CanonicalEquipmentModel.
        """
        hw_revs = [identity.hardware_revision] if identity.hardware_revision else []
        if metadata and metadata.hardware_revision and metadata.hardware_revision not in hw_revs:
            hw_revs.append(metadata.hardware_revision)

        fw_vers = [identity.firmware_version] if identity.firmware_version else []
        if metadata and metadata.firmware_version and metadata.firmware_version not in fw_vers:
            fw_vers.append(metadata.firmware_version)

        resolved_category = (
            identity.category
            or (metadata.category if metadata and metadata.category else None)
            or "Inverter"
        )
        resolved_transport = metadata.transport if metadata else ProtocolTransport.MODBUS_RTU
        default_endianness = metadata.default_endianness if metadata else None

        canonical_model = CanonicalEquipmentModel(
            manufacturer=identity.manufacturer,
            model=identity.exact_model,
            hardware_revisions=hw_revs,
            supported_firmwares=fw_vers,
            transport=resolved_transport,
            category=resolved_category,
            sunspec_base_address=metadata.sunspec_base_address if metadata else None,
            registers=[],
        )

        seen_addresses: dict[tuple[int, int], CanonicalRegisterRecord] = {}
        seen_tags: set[str] = set()

        for table in tables:
            headers = [h.strip().lower() for h in table.headers]
            addr_col = self._find_column(
                headers,
                [
                    "modbus address",
                    "register address",
                    "start address",
                    "starting address",
                    "pdu address",
                    "protocol address",
                    "address (0-based)",
                    "address",
                    "adresse",
                    "offset",
                    "addr",
                    "reg addr",
                    "register",
                    "reg",
                    "dec",
                ],
            )
            name_col = self._find_column(
                headers,
                [
                    "signal name",
                    "register name",
                    "point name",
                    "parameter name",
                    "parameter",
                    "paramètre",
                    "description",
                    "signal",
                    "variable",
                    "name",
                    "nom",
                ],
            )
            type_col = self._find_column(
                headers, ["data type", "datatype", "data format", "value type", "type", "format"]
            )
            scale_col = self._find_column(
                headers,
                [
                    "multiplier",
                    "divisor",
                    "factor",
                    "facteur",
                    "coeff",
                    "coefficient",
                    "scale factor",
                    "scalefactor",
                    "scale",
                    "gain",
                    "ratio",
                ],
            )
            unit_col = self._find_column(headers, ["unit", "unité", "units"])
            action_col = self._find_column(
                headers, ["r/w", "read/write", "access type", "access", "action", "rw"]
            )
            fc_col = self._find_column(
                headers,
                [
                    "read function code",
                    "function code",
                    "read fc",
                    "modbus fc",
                    "func code",
                    "fc",
                    "func",
                ],
            )
            area_col = (
                self._find_column(
                    headers,
                    ["register type", "register area", "modbus area", "register space", "area"],
                )
                if fc_col is None
                else None
            )
            length_col = self._find_column(
                headers,
                [
                    "register count",
                    "reg count",
                    "word count",
                    "words",
                    "registers",
                    "byte length",
                    "bytes",
                    "length (bytes)",
                    "size (bytes)",
                    "length",
                    "size",
                ],
            )

            if addr_col is None or name_col is None:
                # If cannot identify address/name columns, record as unresolved table
                canonical_model.unresolved_rows.append(
                    {"table": table.model_dump(), "reason": "Missing address or name column"}
                )
                continue

            is_explicit_protocol_header = headers[addr_col] in PROTOCOL_ADDRESS_HEADERS
            protocol_address = is_explicit_protocol_header or (
                metadata is not None and metadata.address_base_hint == "0-based"
            )
            one_based_address = (
                not is_explicit_protocol_header
                and metadata is not None
                and metadata.address_base_hint == "1-based"
            )
            scale_header = headers[scale_col] if scale_col is not None else ""
            length_header = headers[length_col] if length_col is not None else ""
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
                    cleaned_addr_str,
                    protocol_address=protocol_address,
                    one_based=one_based_address,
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
                parsed_type = self._parse_type(raw_type, default_endianness=default_endianness)
                if parsed_type is None:
                    canonical_model.unresolved_rows.append(
                        {"row": row, "reason": f"Unresolved register type '{raw_type}'"}
                    )
                    continue
                dtype, endianness, reg_count = parsed_type
                if length_col is not None and len(row) > length_col:
                    raw_len = row[length_col].strip()
                    if raw_len.isdigit():
                        len_val = int(raw_len)
                        is_byte_header = "byte" in length_header
                        is_reg_word_header = "reg" in length_header or "word" in length_header
                        if dtype == RegisterDataType.STRING:
                            if is_byte_header and 1 <= len_val <= 250:
                                reg_count = max(1, (len_val + 1) // 2)
                            elif not is_byte_header and 1 <= len_val <= 125:
                                reg_count = len_val
                        elif is_reg_word_header and len_val == reg_count:
                            reg_count = len_val

                if parsed_addr + reg_count - 1 > 65535:
                    canonical_model.unresolved_rows.append(
                        {
                            "row": row,
                            "reason": f"Register span {parsed_addr}..{parsed_addr + reg_count - 1} exceeds 65535",
                        }
                    )
                    continue

                # 3. Scaling / Factor & Unit Parsing
                raw_scale = (
                    row[scale_col].strip()
                    if scale_col is not None and len(row) > scale_col
                    else "1"
                )
                if not raw_scale:
                    raw_scale = "1"
                scaling = self._parse_scaling(raw_scale, scale_header)
                if scaling is None:
                    canonical_model.unresolved_rows.append(
                        {"row": row, "reason": f"Unresolved register scaling '{raw_scale}'"}
                    )
                    continue
                factor, offset = scaling
                raw_unit = (
                    row[unit_col].strip() if unit_col is not None and len(row) > unit_col else ""
                )
                unit = self._normalize_unit(raw_unit)

                # 4. Action & Function Code
                read_fc = 3
                if fc_col is not None:
                    raw_fc = row[fc_col].strip() if len(row) > fc_col else ""
                    parsed_fc = self._parse_read_fc(raw_fc)
                    if parsed_fc is None:
                        canonical_model.unresolved_rows.append(
                            {"row": row, "reason": f"Unresolved read function code '{raw_fc}'"}
                        )
                        continue
                    read_fc = parsed_fc
                elif area_col is not None and len(row) > area_col:
                    read_fc = self._infer_fc_from_area(row[area_col])
                raw_action = (
                    row[action_col].strip()
                    if action_col is not None and len(row) > action_col
                    else "R"
                )
                is_writable = read_fc in (1, 3) and bool(
                    re.search(
                        r"(?<![a-z0-9])(?:w|rw|r/w|write|read/write|read-write)(?![a-z0-9])",
                        raw_action.lower(),
                    )
                )
                action_code = self._determine_action_code(raw_name, is_writable)

                # 5. SunPM Tag Attribution (Decision 3: strict canonical only or blank, unique per file)
                sunpm_tag: str | None = None
                inferred = infer_sunpm_tag(raw_name, equipment_type=canonical_model.category)
                if inferred and is_canonical_sunpm_tag(inferred) and inferred not in seen_tags:
                    sunpm_tag = inferred

                provenance = ProvenanceRecord(
                    document_sha256=document_sha256,
                    document_title=document_title or "Extracted Manual",
                    page_number=table.page_number,
                    table_index=table.table_index,
                    sheet_name=table.sheet_name,
                    raw_text_snippet=f"{raw_addr} | {raw_name} | {raw_type}",
                    extraction_confidence=table.confidence,
                )

                write_fc: int | None = None
                if is_writable:
                    if read_fc == 1:
                        write_fc = 5
                    elif read_fc == 3:
                        write_fc = 6 if reg_count == 1 else 16

                reg_record = CanonicalRegisterRecord(
                    id=f"REG_{read_fc}_{parsed_addr}_{dtype.value}",
                    name=raw_name,
                    address=parsed_addr,
                    address_base_provenance=addr_base_prov,
                    register_space=REGISTER_SPACES[read_fc],
                    read_fc=read_fc,
                    write_fc=write_fc,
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

                # Deduplicate and detect multi-word overlaps by (read_fc, word_addr)
                overlapping_words = [
                    seen_addresses[(read_fc, parsed_addr + off)]
                    for off in range(reg_count)
                    if (read_fc, parsed_addr + off) in seen_addresses
                ]
                if not overlapping_words:
                    for off in range(reg_count):
                        seen_addresses[(read_fc, parsed_addr + off)] = reg_record
                    canonical_model.registers.append(reg_record)
                    if sunpm_tag:
                        seen_tags.add(sunpm_tag)
                else:
                    previous = overlapping_words[0]
                    same_exact = (
                        previous.address == parsed_addr
                        and previous.register_count == reg_count
                        and previous.model_dump(exclude={"provenance", "canonical_sunpm_tag"})
                        == reg_record.model_dump(exclude={"provenance", "canonical_sunpm_tag"})
                    )
                    tags_conflict = bool(
                        previous.canonical_sunpm_tag
                        and reg_record.canonical_sunpm_tag
                        and previous.canonical_sunpm_tag != reg_record.canonical_sunpm_tag
                    )
                    if not same_exact or tags_conflict:
                        canonical_model.unresolved_rows.append(
                            {
                                "row": row,
                                "reason": f"Conflicting or overlapping records at address {parsed_addr}",
                            }
                        )

        # Sort registers deterministically by (read_fc, address, name)
        canonical_model.registers.sort(key=lambda r: (r.read_fc, r.address, r.name))
        canonical_model.total_registers = len(canonical_model.registers)

        return canonical_model

    def _find_column(self, headers: list[str], candidates: list[str]) -> int | None:
        # Pass 1: exact header match
        for cand in candidates:
            for idx, h in enumerate(headers):
                if h == cand:
                    return idx
        # Pass 2: word-boundary match
        for cand in candidates:
            pattern = rf"(?<![a-z0-9]){re.escape(cand)}(?![a-z0-9])"
            for idx, h in enumerate(headers):
                if re.search(pattern, h):
                    return idx
        # Pass 3: substring fallback for longer descriptors
        for cand in candidates:
            if len(cand) < 4:
                continue
            for idx, h in enumerate(headers):
                if cand in h:
                    return idx
        return None

    def _infer_fc_from_area(self, area_str: str) -> int:
        lower = area_str.strip().lower()
        if "coil" in lower:
            return 1
        if "discrete" in lower:
            return 2
        if "input" in lower:
            return 4
        return 3

    def _normalize_unit(self, raw_unit: str) -> str:
        cleaned = " ".join(raw_unit.split())
        if not cleaned or cleaned in ("-", "--", "N/A", "n/a", "/"):
            return ""
        canonical = canonicalize_unit(cleaned)
        return Generator.sanitize_unit(canonical)

    def _parse_address(
        self, addr_str: str, *, protocol_address: bool = False, one_based: bool = False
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
        if one_based and not protocol_address and val >= 1:
            return val - 1, "documented_1_based_shifted"
        return val, "explicit_protocol_address" if protocol_address else "manual_address_convention"

    def _parse_read_fc(self, raw_fc: str) -> int | None:
        cleaned = raw_fc.strip()
        if not cleaned:
            return None
        normalized = re.sub(r"\bfc[\s\-_:]*", "FC", cleaned, flags=re.IGNORECASE)
        tokens = [t for t in re.split(r"[,;/|&\s]+", normalized) if t]
        if not tokens:
            return None
        parsed_fcs: list[int] = []
        for token in tokens:
            tok = re.sub(r"^fc", "", token, flags=re.IGNORECASE)
            if re.fullmatch(r"0x[0-9a-fA-F]+", tok, re.IGNORECASE):
                fc_val = int(tok, 16)
            elif re.fullmatch(r"[0-9a-fA-F]+h", tok, re.IGNORECASE):
                fc_val = int(tok[:-1], 16)
            elif re.fullmatch(r"[0-9]+", tok):
                fc_val = int(tok)
            else:
                return None
            parsed_fcs.append(fc_val)
        for fc_val in parsed_fcs:
            if fc_val in (1, 2, 3, 4):
                return fc_val
        return None

    def _parse_type(
        self, raw_type: str, default_endianness: Endianness | None = None
    ) -> tuple[RegisterDataType, Endianness, int] | None:
        cleaned = re.sub(r"\s+", " ", raw_type.lower().strip())
        len_match = re.search(r"[\(\[]\s*(\d+)\s*[\)\]]$", cleaned)
        explicit_len = int(len_match.group(1)) if len_match else None
        # Strip array/length suffixes like STRING(16), CHAR[8], U16[2]
        cleaned = re.sub(r"[\(\[]\s*\d+\s*[\)\]]$", "", cleaned).strip()
        resolved = TYPE_MAP.get(cleaned)
        if resolved is None:
            return None
        dtype, endianness, reg_count = resolved
        if dtype == RegisterDataType.STRING and explicit_len is not None and explicit_len >= 1:
            reg_count = min(125, max(1, (explicit_len + 1) // 2))
        explicit_endian = cleaned.endswith(("_w", "_b", "_wb", "_le", "_be"))
        if not explicit_endian and default_endianness is not None:
            if reg_count >= 2 and default_endianness in (
                Endianness.LITTLE_ENDIAN,
                Endianness.MID_BIG_ENDIAN,
                Endianness.MID_LITTLE_ENDIAN,
            ):
                endianness = default_endianness
            elif reg_count == 1 and default_endianness in (
                Endianness.MID_BIG_ENDIAN,
                Endianness.MID_LITTLE_ENDIAN,
            ):
                endianness = default_endianness
        return dtype, endianness, reg_count

    def _parse_scaling(self, raw_scale: str, header: str) -> tuple[float, float] | None:
        clean = raw_scale.strip()
        if not clean:
            return 1.0, 0.0
        lower = clean.lower()
        if lower in {"nan", "+nan", "-nan", "inf", "+inf", "-inf", "infinity"}:
            return None
        if header == "divisor":
            try:
                val = float(clean.replace(",", "."))
                if not math.isfinite(val) or val == 0.0:
                    return None
                return 1.0 / val, 0.0
            except (ValueError, ZeroDivisionError):
                return None
        parsed = parse_scaling_expression(clean)
        if parsed is not None:
            factor, offset = parsed
        else:
            try:
                factor = float(clean.replace(",", "."))
                offset = 0.0
            except ValueError:
                return None
        if not math.isfinite(factor) or not math.isfinite(offset) or factor == 0.0:
            return None
        if (
            header in {"scale", "scaling", "gain", "ratio"}
            and offset == 0.0
            and abs(factor) > 1
            and re.fullmatch(r"[+-]?\d+(?:[.,]\d+)?", clean)
        ):
            return None
        return factor, offset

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
