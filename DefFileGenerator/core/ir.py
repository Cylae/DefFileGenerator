"""Canonical Modbus Intermediate Representation v3 (IR v3).

Provides a 3-layer intermediate representation separating:
1. Source Facts (`SourceFact`): immutable extraction provenance.
2. Normalized Protocol Semantics (`IRRegister`, `IRModel`, `TagAttribution`).
3. Target Lowering Contract (`validate_ir_schema`, `ir_to_webdyn_rows`, and
   lossless adapters to/from `CanonicalEquipmentModel` and extracted rows).
"""

from __future__ import annotations

import csv
import importlib.resources
import io
import json
import math
import re
from collections import defaultdict, deque
from collections.abc import Iterable, Mapping
from functools import lru_cache
from pathlib import Path
from typing import Annotated, Any, Literal

from pydantic import BaseModel, BeforeValidator, ConfigDict, Field, model_validator

from DefFileGenerator.core.models import (
    ALLOWED_ACTIONS,
    MAX_MODBUS_ADDRESS,
    MIN_MODBUS_ADDRESS,
)
from DefFileGenerator.core.protocol_intel import (
    VALID_ADDRESS_CONVENTIONS,
    apply_byte_order,
    canonicalize_unit,
    extract_embedded_unit,
    parse_scaling_expression,
    resolve_modicon_address_str,
)
from DefFileGenerator.core.sanitization import (
    calculate_coefficients,
    normalize_protocol,
    parse_numeric,
)
from DefFileGenerator.core.types_and_addresses import (
    determine_info1,
    get_register_count,
    normalize_address_val,
    normalize_type,
    validate_address,
    validate_type,
)
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    CanonicalRegisterRecord,
    Endianness,
    ProtocolTransport,
    ProvenanceRecord,
    RegisterDataType,
    RegisterSpace,
)

IR_SCHEMA_VERSION: Literal["3.0"] = "3.0"

AddressConvention = Literal[
    "none",
    "auto",
    "modicon5",
    "modicon6",
    "one_based",
    "documented_0_based",
    "inferred_1_based",
]
IREndianness = Literal["ABCD", "CDAB", "BADC", "DCBA"]
IRRegisterSpace = Literal["coil", "discrete_input", "holding_register", "input_register"]
DiscoveryRole = Literal["measurement", "alarm", "event", "param", "command", "reserved"]
IRDisposition = Literal["VALIDATED", "REVIEW_REQUIRED", "SKIPPED", "FAILED"]

_VALID_IR_DATA_TYPE_RE = re.compile(
    r"^(U8|I8|U16|I16|U32|I32|U64|I64|F32|F64|BITS|BITFIELD16|BITFIELD32|STRING|STR[1-9][0-9]*|RAW|IP|IPV6|MAC)$"
)
_BYTE_ORDER_SUFFIX_RE = re.compile(r"_(WB|W|B)$", re.IGNORECASE)

ENDIANNESS_TO_DISCOVERY: dict[IREndianness, Endianness] = {
    "ABCD": Endianness.BIG_ENDIAN,
    "CDAB": Endianness.LITTLE_ENDIAN,
    "BADC": Endianness.MID_BIG_ENDIAN,
    "DCBA": Endianness.MID_LITTLE_ENDIAN,
}

DISCOVERY_TO_ENDIANNESS: dict[Endianness, IREndianness] = {
    Endianness.BIG_ENDIAN: "ABCD",
    Endianness.LITTLE_ENDIAN: "CDAB",
    Endianness.MID_BIG_ENDIAN: "BADC",
    Endianness.MID_LITTLE_ENDIAN: "DCBA",
}

IR_TYPE_TO_DISCOVERY: dict[str, RegisterDataType] = {
    "U8": RegisterDataType.U16,
    "I8": RegisterDataType.S16,
    "U16": RegisterDataType.U16,
    "I16": RegisterDataType.S16,
    "U32": RegisterDataType.U32,
    "I32": RegisterDataType.S32,
    "U64": RegisterDataType.U64,
    "I64": RegisterDataType.S64,
    "F32": RegisterDataType.FLOAT32,
    "F64": RegisterDataType.FLOAT64,
    "BITS": RegisterDataType.BITFIELD16,
    "BITFIELD16": RegisterDataType.BITFIELD16,
    "BITFIELD32": RegisterDataType.BITFIELD32,
    "STRING": RegisterDataType.STRING,
    "RAW": RegisterDataType.STRING,
    "IP": RegisterDataType.U32,
    "IPV6": RegisterDataType.STRING,
    "MAC": RegisterDataType.U64,
}

DISCOVERY_TYPE_TO_IR: dict[RegisterDataType, str] = {
    RegisterDataType.U16: "U16",
    RegisterDataType.S16: "I16",
    RegisterDataType.U32: "U32",
    RegisterDataType.S32: "I32",
    RegisterDataType.U64: "U64",
    RegisterDataType.S64: "I64",
    RegisterDataType.FLOAT32: "F32",
    RegisterDataType.FLOAT64: "F64",
    RegisterDataType.STRING: "STRING",
    RegisterDataType.BITFIELD16: "BITFIELD16",
    RegisterDataType.BITFIELD32: "BITFIELD32",
}

SPACE_TO_FC: dict[IRRegisterSpace, int] = {
    "coil": 1,
    "discrete_input": 2,
    "holding_register": 3,
    "input_register": 4,
}

FC_TO_SPACE: dict[int, IRRegisterSpace] = {
    1: "coil",
    2: "discrete_input",
    3: "holding_register",
    4: "input_register",
}

WEBDYN_ACTION_TO_ROLE: dict[str, DiscoveryRole] = {
    "0": "reserved",
    "1": "command",
    "2": "measurement",
    "4": "measurement",
    "6": "measurement",
    "7": "measurement",
    "8": "param",
    "9": "alarm",
    "10": "param",
}

ROLE_TO_WEBDYN_ACTION: dict[DiscoveryRole, str] = {
    "measurement": "4",
    "alarm": "9",
    "event": "4",
    "param": "8",
    "command": "1",
    "reserved": "0",
}

DISCOVERY_ACTION_TO_ROLE: dict[int, DiscoveryRole] = {
    1: "alarm",
    2: "event",
    3: "param",
    4: "measurement",
}

ROLE_TO_DISCOVERY_ACTION: dict[DiscoveryRole, int] = {
    "alarm": 1,
    "event": 2,
    "param": 3,
    "command": 3,
    "measurement": 4,
    "reserved": 4,
}


def _reject_bool(value: Any) -> Any:
    if isinstance(value, bool):
        raise ValueError("Boolean value is not permitted for numeric IR field")
    return value


StrictInt = Annotated[int, BeforeValidator(_reject_bool)]
StrictFloat = Annotated[float, BeforeValidator(_reject_bool)]

_EXPECTED_WORD_COUNTS: dict[str, int] = {
    "U8": 1,
    "I8": 1,
    "U16": 1,
    "I16": 1,
    "BITS": 1,
    "BITFIELD16": 1,
    "U32": 2,
    "I32": 2,
    "F32": 2,
    "IP": 2,
    "BITFIELD32": 2,
    "MAC": 3,
    "U64": 4,
    "I64": 4,
    "F64": 4,
    "IPV6": 8,
}


class SourceFact(BaseModel):
    """Layer 1: Immutable extracted document provenance for one register."""

    model_config = ConfigDict(extra="forbid")

    document_sha256: str = ""
    document_title: str = ""
    source_format: str = ""
    page_number: StrictInt | None = Field(default=None, ge=1)
    sheet_name: str | None = None
    table_index: StrictInt | None = Field(default=None, ge=0)
    cell_range: str | None = None
    raw_address: str = ""
    raw_type: str = ""
    raw_fc: str = ""
    raw_scaling: str = ""
    raw_unit: str = ""
    raw_access: str = ""
    raw_text_snippet: str = ""
    extraction_confidence: StrictFloat = Field(default=1.0, ge=0.0, le=1.0)
    is_ocr: bool = False
    needs_review: bool = False

    @model_validator(mode="after")
    def _validate_finite_confidence(self) -> SourceFact:
        if not math.isfinite(self.extraction_confidence):
            raise ValueError("extraction_confidence must be finite")
        return self


class TagAttribution(BaseModel):
    """Explainable semantic tag assignment with confidence and evidence."""

    model_config = ConfigDict(extra="forbid", from_attributes=True)

    tag: str
    confidence: StrictFloat = Field(default=1.0, ge=0.0, le=1.0)
    evidence: str = ""
    source_rule: str = "explicit"

    @model_validator(mode="after")
    def _validate_tag_fields(self) -> TagAttribution:
        if not math.isfinite(self.confidence):
            raise ValueError("TagAttribution.confidence must be finite")
        if not self.tag.strip():
            self.confidence = 0.0
        return self

    def as_tuple(self) -> tuple[str, float, str]:
        return self.tag, self.confidence, self.evidence


class IRRegister(BaseModel):
    """Layer 2: Normalized Modbus protocol and semantic register model."""

    model_config = ConfigDict(extra="forbid")

    id: str = Field(min_length=1)
    name: str = Field(min_length=1)
    address: StrictInt = Field(ge=MIN_MODBUS_ADDRESS, le=MAX_MODBUS_ADDRESS)
    address_convention_applied: AddressConvention = "none"
    register_space: IRRegisterSpace = "holding_register"
    read_fc: StrictInt = 3
    write_fc: StrictInt | None = None
    data_type: str = "U16"
    endianness: IREndianness = "ABCD"
    register_count: StrictInt = Field(default=1, ge=1, le=125)
    bit_offset: StrictInt | None = Field(default=None, ge=0, le=31)
    bit_width: StrictInt | None = Field(default=None, ge=1, le=32)
    byte_length: StrictInt | None = Field(default=None, ge=1)
    factor: StrictFloat = 1.0
    offset: StrictFloat = 0.0
    scale_factor_ref: str | None = None
    unit: str = ""
    webdyn_action: str = "4"
    discovery_role: DiscoveryRole = "measurement"
    discovery_action_code: StrictInt | None = None
    is_writable: bool = False
    is_optional: bool = False
    info4: str = ""
    tag_attribution: TagAttribution | None = None
    bitfields: dict[str, StrictInt] | None = None
    enums: dict[str, str] | None = None
    sentinels: list[StrictInt] = Field(default_factory=list)
    hardware_revisions: list[str] = Field(default_factory=list)
    supported_firmwares: list[str] = Field(default_factory=list)
    disposition: IRDisposition = "VALIDATED"
    source_fact: SourceFact | None = None

    @property
    def tag(self) -> str:
        return self.tag_attribution.tag if self.tag_attribution is not None else ""

    @model_validator(mode="after")
    def _validate_invariants(self) -> IRRegister:
        self.data_type = self.data_type.strip().upper()
        if not _VALID_IR_DATA_TYPE_RE.fullmatch(self.data_type):
            raise ValueError(f"Unsupported IR data_type: {self.data_type!r}")
        if self.read_fc not in (1, 2, 3, 4):
            raise ValueError(f"read_fc must be 1..4, got {self.read_fc}")
        expected_space = FC_TO_SPACE[self.read_fc]
        if self.register_space != expected_space:
            raise ValueError(
                f"register_space {self.register_space!r} conflicts with read_fc={self.read_fc}"
            )
        if self.write_fc is not None:
            if self.write_fc not in (5, 6, 15, 16):
                raise ValueError(f"write_fc must be 5, 6, 15, or 16, got {self.write_fc}")
            if self.read_fc == 1 and self.write_fc not in (5, 15):
                raise ValueError("Coil register write_fc must be 5 or 15")
            if self.read_fc == 3 and self.write_fc not in (6, 16):
                raise ValueError("Holding register write_fc must be 6 or 16")
            if self.read_fc in (2, 4):
                raise ValueError(f"Read-only space FC {self.read_fc} cannot have write_fc")
        if self.is_writable and self.read_fc in (2, 4):
            raise ValueError(f"Read-only space FC {self.read_fc} cannot be writable")
        if not (math.isfinite(self.factor) and self.factor != 0.0):
            raise ValueError(f"factor must be finite and non-zero, got {self.factor!r}")
        if not math.isfinite(self.offset):
            raise ValueError(f"offset must be finite, got {self.offset!r}")
        if self.webdyn_action not in ALLOWED_ACTIONS:
            raise ValueError(f"Invalid Webdyn action code: {self.webdyn_action!r}")

        expected_words = _EXPECTED_WORD_COUNTS.get(self.data_type)
        if expected_words is not None:
            if self.register_count != expected_words:
                raise ValueError(
                    f"data_type {self.data_type!r} requires register_count={expected_words}, "
                    f"got {self.register_count}"
                )
        elif self.data_type.startswith("STR") and self.data_type != "STRING":
            declared_bytes = int(self.data_type[3:])
            if self.byte_length is not None and self.byte_length != declared_bytes:
                raise ValueError(
                    f"data_type {self.data_type!r} conflicts with byte_length={self.byte_length}"
                )
            exp_str_words = (declared_bytes + 1) // 2
            if self.register_count != exp_str_words:
                raise ValueError(
                    f"data_type {self.data_type!r} requires register_count={exp_str_words}, "
                    f"got {self.register_count}"
                )
        elif self.data_type in {"STRING", "RAW"} and self.byte_length is not None:
            exp_var_words = (self.byte_length + 1) // 2
            if self.register_count != exp_var_words:
                raise ValueError(
                    f"data_type {self.data_type!r} with byte_length={self.byte_length} "
                    f"requires register_count={exp_var_words}, got {self.register_count}"
                )

        if self.address + self.register_count - 1 > MAX_MODBUS_ADDRESS:
            raise ValueError(
                f"Register span {self.address}..{self.address + self.register_count - 1} exceeds 65535"
            )
        if self.data_type == "RAW":
            blen = self.byte_length or (self.register_count * 2)
            if blen % 2 != 0:
                raise ValueError(f"RAW byte_length must be even, got {blen}")
        if self.data_type in {"BITS", "BITFIELD16"}:
            if self.bit_width is not None and self.bit_width > 16:
                raise ValueError(
                    f"{self.data_type} bit_width cannot exceed 16, got {self.bit_width}"
                )
            if self.bit_offset is not None:
                if not (0 <= self.bit_offset <= 15):
                    raise ValueError(
                        f"{self.data_type} bit_offset must be in 0..15, got {self.bit_offset}"
                    )
                if self.bit_offset + (self.bit_width or 1) > 16:
                    raise ValueError(
                        f"Bit slice {self.bit_offset}+{self.bit_width or 1} exceeds 16-bit boundary"
                    )
        elif self.data_type in {"U8", "I8"}:
            if self.bit_offset is not None and self.bit_offset not in {0, 8}:
                raise ValueError(
                    f"{self.data_type} bit_offset must be 0 or 8, got {self.bit_offset}"
                )
            if self.bit_width is not None and self.bit_width != 8:
                raise ValueError(f"{self.data_type} bit_width must be 8, got {self.bit_width}")
        elif self.bit_offset is not None or self.bit_width is not None:
            max_bits = 32 if self.data_type == "BITFIELD32" else 16
            if self.bit_width is not None and self.bit_width > max_bits:
                raise ValueError(
                    f"{self.data_type} bit_width cannot exceed {max_bits}, got {self.bit_width}"
                )
            if self.bit_offset is not None and self.bit_offset + (self.bit_width or 1) > max_bits:
                raise ValueError(
                    f"Bit slice {self.bit_offset}+{self.bit_width or 1} exceeds {max_bits}-bit boundary"
                )
        return self

    def webdyn_type(self) -> str:
        """Render canonical WebdynSunPM Info3 type code with byte-order suffix."""
        dt = self.data_type
        if dt == "BITS":
            return "BITS"
        if dt == "BITFIELD16":
            if (
                self.bit_offset is not None
                and self.bit_width is not None
                and not (self.bit_offset == 0 and self.bit_width == 16)
            ):
                return "BITS"
            return apply_byte_order("U16", self.endianness)
        if dt == "BITFIELD32":
            return apply_byte_order("U32", self.endianness)
        if dt in {"IP", "IPV6", "MAC", "RAW", "U8", "I8"}:
            return dt
        if dt.startswith("STR") and dt != "STRING":
            return (
                "STRING"
                if self.endianness == "ABCD"
                else apply_byte_order("STRING", self.endianness)
            )
        if dt == "STRING":
            return apply_byte_order("STRING", self.endianness)
        return apply_byte_order(dt, self.endianness)

    def webdyn_address(self) -> str:
        """Render canonical WebdynSunPM Info2 address token (preserving sub-fields)."""
        dt = self.data_type
        if dt == "BITS" or (
            dt == "BITFIELD16"
            and self.bit_offset is not None
            and self.bit_width is not None
            and not (self.bit_offset == 0 and self.bit_width == 16)
        ):
            off = self.bit_offset if self.bit_offset is not None else 0
            wid = self.bit_width if self.bit_width is not None else 16
            return f"{self.address}_{off}_{wid}"
        if dt in {"U8", "I8"} and self.bit_offset in {0, 8}:
            byte_idx = 0 if self.bit_offset == 0 else 1
            return f"{self.address}_{byte_idx}"
        if dt in {"STRING", "RAW"} or (dt.startswith("STR") and dt != "STRING"):
            if dt.startswith("STR") and dt[3:].isdigit():
                blen = self.byte_length or int(dt[3:])
            else:
                blen = self.byte_length or (self.register_count * 2)
            return f"{self.address}_{blen}"
        return str(self.address)


class IRModel(BaseModel):
    """Canonical Modbus IR v3 top-level equipment definition."""

    model_config = ConfigDict(extra="forbid")

    ir_schema_version: Literal["3.0"] = IR_SCHEMA_VERSION
    manufacturer: str = Field(default="Manufacturer", min_length=1)
    model: str = Field(default="Model", min_length=1)
    category: str = Field(default="Inverter", min_length=1)
    protocol: str = Field(default="Modbus", min_length=1)
    forced_write: str = ""
    transport: str = "Modbus"
    hardware_revisions: list[str] = Field(default_factory=list)
    supported_firmwares: list[str] = Field(default_factory=list)
    sunspec_base_address: StrictInt | None = Field(default=None, ge=0, le=65535)
    registers: list[IRRegister] = Field(default_factory=list)
    unresolved_rows: list[dict[str, Any]] = Field(default_factory=list)
    quality_scorecard: dict[str, Any] | None = None
    metadata: dict[str, Any] = Field(default_factory=dict)

    def gateway_blocker(self) -> str | None:
        """Reject unresolved inputs before either gateway sees a partial register list."""
        if self.unresolved_rows:
            return "Resolve all quarantined rows before gateway export."
        for register in self.registers:
            source = register.source_fact
            if register.disposition != "VALIDATED" or (
                source and (source.needs_review or source.is_ocr)
            ):
                return "A source row requires independent review before gateway export."
            if register.scale_factor_ref:
                return "Resolve the device scale factor before gateway export."
        return None

    def to_json(self, *, indent: int = 2) -> str:
        """Serialize deterministically to Canonical IR v3 JSON."""
        return json.dumps(
            self.model_dump(mode="json"), indent=indent, sort_keys=True, allow_nan=False
        )

    @classmethod
    def from_json(cls, text: str) -> IRModel:
        """Parse and validate Canonical IR v3 JSON against schema and model invariants."""
        payload = json.loads(text)
        if not isinstance(payload, dict):
            raise ValueError("IR v3 JSON root must be an object")
        errors = validate_ir_schema(payload)
        if errors:
            raise ValueError(f"IR v3 schema validation failed: {'; '.join(errors)}")
        return cls.model_validate(payload)


@lru_cache(maxsize=1)
def load_ir_schema_v3() -> dict[str, Any]:
    """Load the authoritative JSON Schema for Canonical Modbus IR v3."""
    try:
        raw = (
            importlib.resources.files("DefFileGenerator.core")
            .joinpath("ir_schema_v3.json")
            .read_text(encoding="utf-8")
        )
    except (FileNotFoundError, ModuleNotFoundError):
        raw = Path(__file__).resolve().with_name("ir_schema_v3.json").read_text(encoding="utf-8")
    loaded: dict[str, Any] = json.loads(raw)
    return loaded


def validate_ir_schema(payload: Mapping[str, Any]) -> list[str]:
    """Validate an IR v3 JSON dictionary against `ir_schema_v3.json` rules."""
    schema = load_ir_schema_v3()
    errors: list[str] = []

    required_top = set(schema.get("required", ()))
    allowed_top = set(schema.get("properties", {}).keys())
    for req in sorted(required_top):
        if req not in payload:
            errors.append(f"Missing required field {req!r}")
    for key in payload:
        if key not in allowed_top:
            errors.append(f"Unexpected top-level property {key!r}")

    if payload.get("ir_schema_version") != "3.0":
        errors.append(f"Expected ir_schema_version='3.0', got {payload.get('ir_schema_version')!r}")

    for str_key in ("manufacturer", "model", "category", "protocol"):
        val = payload.get(str_key)
        if not isinstance(val, str) or not val.strip():
            errors.append(f"Field {str_key!r} must be a non-empty string")

    if isinstance(payload.get("sunspec_base_address"), bool):
        errors.append("Field 'sunspec_base_address' must not be boolean")

    regs = payload.get("registers")
    if not isinstance(regs, list):
        errors.append("Field 'registers' must be an array")
        return errors

    reg_def = schema["$defs"]["IRRegister"]
    reg_required = set(reg_def["required"])
    reg_allowed = set(reg_def["properties"].keys())
    reg_numeric_fields = (
        "address",
        "read_fc",
        "write_fc",
        "register_count",
        "bit_offset",
        "bit_width",
        "byte_length",
        "factor",
        "offset",
        "discovery_action_code",
    )
    for idx, reg in enumerate(regs):
        if not isinstance(reg, Mapping):
            errors.append(f"registers[{idx}] must be an object")
            continue
        for req in sorted(reg_required):
            if req not in reg:
                errors.append(f"registers[{idx}] missing required field {req!r}")
        for key in reg:
            if key not in reg_allowed:
                errors.append(f"registers[{idx}] has unexpected property {key!r}")
        for num_field in reg_numeric_fields:
            if isinstance(reg.get(num_field), bool):
                errors.append(f"registers[{idx}].{num_field} must not be boolean")
        tag_attr = reg.get("tag_attribution")
        if isinstance(tag_attr, Mapping) and isinstance(tag_attr.get("confidence"), bool):
            errors.append(f"registers[{idx}].tag_attribution.confidence must not be boolean")
        src_fact = reg.get("source_fact")
        if isinstance(src_fact, Mapping):
            for sf_num in ("page_number", "table_index", "extraction_confidence"):
                if isinstance(src_fact.get(sf_num), bool):
                    errors.append(f"registers[{idx}].source_fact.{sf_num} must not be boolean")
        sentinels = reg.get("sentinels")
        if isinstance(sentinels, list) and any(isinstance(s, bool) for s in sentinels):
            errors.append(f"registers[{idx}].sentinels must not contain booleans")

    if not errors:
        try:
            IRModel.model_validate(dict(payload))
        except Exception as exc:
            errors.append(str(exc))
    return errors


def _extract_endianness_and_base_type(
    raw_type: str,
    explicit_byte_order: IREndianness | None = None,
) -> tuple[str, IREndianness]:
    """Split a Webdyn or vendor type token into (base_ir_type, endianness)."""
    cleaned = raw_type.strip()
    upper = cleaned.upper()

    inferred_endian: IREndianness | None = None
    suffix_match = _BYTE_ORDER_SUFFIX_RE.search(upper)
    if suffix_match:
        suf = suffix_match.group(1).upper()
        if suf == "W":
            inferred_endian = "CDAB"
        elif suf == "B":
            inferred_endian = "BADC"
        elif suf == "WB":
            inferred_endian = "DCBA"
    elif "DCBA" in cleaned.upper():
        inferred_endian = "DCBA"
    elif "BADC" in cleaned.upper():
        inferred_endian = "BADC"
    elif "CDAB" in cleaned.upper():
        inferred_endian = "CDAB"
    elif "ABCD" in cleaned.upper():
        inferred_endian = "ABCD"

    norm = normalize_type(cleaned)
    base = _BYTE_ORDER_SUFFIX_RE.sub("", norm).upper()
    if suffix_match and inferred_endian is None:
        inferred_endian = "ABCD"
    if not inferred_endian:
        norm_suffix = _BYTE_ORDER_SUFFIX_RE.search(norm)
        if norm_suffix:
            ns = norm_suffix.group(1).upper()
            inferred_endian = "CDAB" if ns == "W" else ("BADC" if ns == "B" else "DCBA")

    endian: IREndianness = inferred_endian or explicit_byte_order or "ABCD"
    if base.startswith("STR") and base != "STRING" and base[3:].isdigit():
        return base, endian
    if not _VALID_IR_DATA_TYPE_RE.fullmatch(base):
        base = "U16"
    return base, endian


def _parse_address_parts(
    raw_addr: str,
    base_type: str,
    address_convention: str,
) -> tuple[int, int | None, int | None, int | None]:
    """Parse (address, bit_offset, bit_width, byte_length) from raw or Webdyn address."""
    addr_work = raw_addr.strip()
    if address_convention != "none":
        addr_work, _ = resolve_modicon_address_str(addr_work, address_convention)

    parts = addr_work.split("_")
    norm_base = normalize_address_val(parts[0])
    base_addr = int(norm_base)
    bit_offset: int | None = None
    bit_width: int | None = None
    byte_length: int | None = None

    if base_type in {"BITS", "BITFIELD16"}:
        if len(parts) == 3:
            bit_offset = int(parts[1])
            bit_width = int(parts[2])
        else:
            bit_offset = 0
            bit_width = 16
    elif base_type in {"U8", "I8"} and len(parts) == 2 and parts[1] in {"0", "1"}:
        bit_offset = 0 if parts[1] == "0" else 8
        bit_width = 8
    elif base_type in {"STRING", "RAW"} or (base_type.startswith("STR") and base_type != "STRING"):
        if len(parts) == 2 and parts[1].isdigit():
            byte_length = int(parts[1])
        elif base_type.startswith("STR") and base_type[3:].isdigit():
            byte_length = int(base_type[3:])

    return base_addr, bit_offset, bit_width, byte_length


def _infer_action_and_role(
    raw_action: str,
    read_fc: int,
    tag: str,
    name: str,
    raw_access: str = "",
) -> tuple[str, DiscoveryRole, int, bool, int | None]:
    """Resolve (webdyn_action, discovery_role, discovery_action_code, is_writable, write_fc)."""
    act = raw_action.strip().upper()
    acc = raw_access.strip().upper()
    token = act or acc

    is_writable = False
    webdyn_action = "4"
    role: DiscoveryRole = "measurement"

    if token == "0":
        webdyn_action = "0"
        role = "reserved"
    elif token in {
        "1",
        "W",
        "WO",
        "WRITE",
        "WRITE-ONLY",
        "WRITE ONLY",
        "RW",
        "R/W",
        "READ/WRITE",
        "READ-WRITE",
    }:
        if read_fc in {1, 3}:
            webdyn_action = "1"
            role = "command" if tag.startswith("CMD_") else "param"
            is_writable = True
        else:
            webdyn_action = "4"
            role = "measurement"
    elif token == "9" or tag.startswith("ALARM_") or tag in {"FAULT_CODE", "ALARM"}:
        webdyn_action = "9"
        role = "alarm"
    elif token == "8":
        webdyn_action = "8"
        role = "param"
    elif token == "10":
        webdyn_action = "10"
        role = "param"
    elif token == "2":
        webdyn_action = "2"
        role = "measurement"
    elif token in ALLOWED_ACTIONS:
        webdyn_action = token
        role = WEBDYN_ACTION_TO_ROLE.get(token, "measurement")
    elif token in {"R", "RO", "READ", "READ-ONLY", "READ ONLY"}:
        if any(
            kw in name.lower()
            for kw in ("alarm", "fault", "error", "warning", "alert", "trip", "defaut", "défaut")
        ):
            webdyn_action = "9"
            role = "alarm"
        else:
            webdyn_action = "4"
            role = "measurement"
    else:
        if read_fc in {2, 4}:
            webdyn_action = "4"
            role = "measurement"
        elif tag.startswith("CMD_"):
            webdyn_action = "1"
            role = "command"
            is_writable = True
        else:
            webdyn_action = "4"
            role = "measurement"

    if is_writable and read_fc in {1, 3}:
        write_fc: int | None = 5 if read_fc == 1 else 6
    else:
        write_fc = None

    disc_code = ROLE_TO_DISCOVERY_ACTION[role]
    return webdyn_action, role, disc_code, is_writable, write_fc


def _pick_field(row: Mapping[str, Any], *keys: str, default: str = "") -> str:
    lower_map = {str(k).lower().strip(): v for k, v in row.items() if k is not None}
    for key in keys:
        val = lower_map.get(key.lower())
        if val is not None and str(val).strip() != "":
            return str(val).strip()
    return default


def ir_from_extracted_rows(
    rows: Iterable[Mapping[str, Any]],
    *,
    manufacturer: str = "Manufacturer",
    model: str = "Model",
    category: str = "Inverter",
    protocol: str = "Modbus",
    forced_write: str = "",
    transport: str = "Modbus",
    address_convention: str = "none",
    byte_order: IREndianness | None = None,
    canonicalize_units: bool = True,
    extract_units_from_name: bool = True,
    source_format: str = "extracted",
    document_title: str = "",
    document_sha256: str = "",
) -> IRModel:
    """Build a Canonical IR v3 model from extracted or Webdyn-normalized row dictionaries."""
    if address_convention not in VALID_ADDRESS_CONVENTIONS:
        raise ValueError(f"Unknown address convention: {address_convention!r}")

    ir_regs: list[IRRegister] = []
    unresolved: list[dict[str, Any]] = []

    for idx, raw_row in enumerate(rows, start=1):
        if not any(v is not None and str(v).strip() != "" for v in raw_row.values()):
            continue

        raw_name = _pick_field(raw_row, "Name", "name")
        raw_addr = _pick_field(raw_row, "Info2", "Address", "address")
        raw_fc = _pick_field(
            raw_row, "Info1", "RegisterType", "registertype", "Function", "FunctionCode", "FC"
        )
        raw_type = _pick_field(raw_row, "Info3", "Type", "type", default="U16")
        raw_tag = _pick_field(raw_row, "Tag", "tag")
        raw_factor = _pick_field(raw_row, "CoefA", "Factor", "factor", default="1")
        raw_offset = _pick_field(raw_row, "CoefB", "Offset", "offset", default="0")
        raw_sf = _pick_field(raw_row, "ScaleFactor", "scalefactor", default="")
        raw_unit = _pick_field(raw_row, "Unit", "unit")
        raw_action = _pick_field(raw_row, "Action", "action")
        raw_access = _pick_field(raw_row, "ReadWrite", "Access", "access")
        info4 = _pick_field(raw_row, "Info4", "info4")
        sf_ref = _pick_field(raw_row, "ScaleFactorRef", "scale_factor_ref") or None

        if not raw_addr:
            unresolved.append({"row_index": idx, "reason": "missing_address", "row": dict(raw_row)})
            continue

        name = raw_name or f"Register_{raw_addr}"
        unit = raw_unit
        if extract_units_from_name and not unit:
            cleaned_name, extracted_unit = extract_embedded_unit(name)
            if extracted_unit:
                name = cleaned_name
                unit = extracted_unit
        if canonicalize_units and unit:
            unit = canonicalize_unit(unit)

        inferred_fc_str: str | None = None
        if address_convention != "none":
            _, inferred_fc_str = resolve_modicon_address_str(raw_addr, address_convention)
        fc_source = raw_fc or inferred_fc_str or "3"
        fc_errors: list[str] = []

        def _fc_diag(
            _line: int,
            code: str,
            _field: str,
            _msg: str,
            *,
            _errs: list[str] = fc_errors,
            **_kw: Any,
        ) -> None:
            if code == "UNKNOWN_REGISTER_TYPE":
                _errs.append(code)

        read_fc = int(determine_info1(fc_source, line_num=idx, record_fn=_fc_diag))
        if raw_fc and fc_errors:
            unresolved.append(
                {"row_index": idx, "reason": "invalid_function_code", "row": dict(raw_row)}
            )
            continue

        width = {"modicon5": 5, "modicon6": 6}.get(address_convention)
        if (
            inferred_fc_str
            and raw_fc
            and (width is None or len(raw_addr.partition("_")[0]) == width)
            and str(read_fc) != determine_info1(inferred_fc_str)
        ):
            unresolved.append(
                {"row_index": idx, "reason": "function_space_conflict", "row": dict(raw_row)}
            )
            continue

        raw_type_provided = bool(_pick_field(raw_row, "Info3", "Type", "type", default=""))
        if raw_type_provided and not validate_type(raw_type):
            unresolved.append({"row_index": idx, "reason": "invalid_type", "row": dict(raw_row)})
            continue

        base_type, endianness = _extract_endianness_and_base_type(raw_type, byte_order)
        try:
            addr_int, bit_off, bit_wid, byte_len = _parse_address_parts(
                raw_addr, base_type, address_convention
            )
        except (ValueError, IndexError):
            unresolved.append({"row_index": idx, "reason": "invalid_address", "row": dict(raw_row)})
            continue

        if base_type == "STRING" and byte_len is None:
            length_field = _pick_field(raw_row, "Length", "length")
            if length_field.isdigit() and int(length_field) > 0:
                byte_len = int(length_field)

        if base_type == "BITS" and bit_off is not None and bit_wid is not None:
            webdyn_addr_for_count = f"{addr_int}_{bit_off}_{bit_wid}"
        elif byte_len is not None:
            webdyn_addr_for_count = f"{addr_int}_{byte_len}"
        else:
            webdyn_addr_for_count = str(addr_int)

        webdyn_type_for_check = "STRING" if base_type.startswith("STR") else base_type
        if not validate_address(webdyn_addr_for_count, webdyn_type_for_check, strict=True):
            unresolved.append(
                {"row_index": idx, "reason": "address_out_of_bounds", "row": dict(raw_row)}
            )
            continue

        reg_count = max(1, get_register_count(base_type, webdyn_addr_for_count))

        factor_str = raw_factor
        offset_str = raw_offset
        if factor_str and not math.isfinite(parse_numeric(factor_str, default=math.nan)):
            parsed_expr = parse_scaling_expression(factor_str)
            if parsed_expr is not None:
                expr_gain, expr_offset = parsed_expr
                factor_str = str(expr_gain)
                if expr_offset != 0.0:
                    base_off = parse_numeric(offset_str, default=0.0)
                    offset_str = str(base_off + expr_offset)

        try:
            coef_a_s, coef_b_s = calculate_coefficients(
                factor_str, offset_str, raw_sf, reject_invalid=True
            )
            factor_val = float(coef_a_s)
            offset_val = float(coef_b_s)
        except ValueError:
            unresolved.append({"row_index": idx, "reason": "invalid_scaling", "row": dict(raw_row)})
            continue

        if factor_val == 0.0 or not math.isfinite(factor_val) or not math.isfinite(offset_val):
            unresolved.append(
                {"row_index": idx, "reason": "non_finite_scaling", "row": dict(raw_row)}
            )
            continue

        webdyn_action, role, disc_code, is_writable, write_fc = _infer_action_and_role(
            raw_action, read_fc, raw_tag, name, raw_access
        )
        if write_fc == 6 and reg_count > 1:
            write_fc = 16
        elif write_fc == 5 and reg_count > 1:
            write_fc = 15

        is_ocr = raw_row.get("is_ocr", False)
        review_flag = raw_row.get("needs_review", False)
        raw_conf = raw_row.get("extraction_confidence", 1.0)
        if (
            type(is_ocr) is not bool
            or type(review_flag) is not bool
            or type(raw_conf) not in (int, float)
            or not 0 <= raw_conf <= 1
        ):
            unresolved.append(
                {"row_index": idx, "reason": "invalid_review_metadata", "row": dict(raw_row)}
            )
            continue
        needs_review = is_ocr or review_flag
        conf_val = float(raw_conf)

        source_fact = SourceFact(
            document_sha256=str(raw_row.get("document_sha256", document_sha256) or ""),
            document_title=str(raw_row.get("document_title", document_title) or ""),
            source_format=str(raw_row.get("source_format", source_format) or ""),
            page_number=int(raw_row["page_number"]) if raw_row.get("page_number") else None,
            sheet_name=str(raw_row["sheet_name"]) if raw_row.get("sheet_name") else None,
            table_index=int(raw_row["table_index"])
            if raw_row.get("table_index") is not None
            else None,
            cell_range=str(raw_row["cell_range"]) if raw_row.get("cell_range") else None,
            raw_address=str(
                raw_row.get("raw_address") if raw_row.get("raw_address") is not None else raw_addr
            ),
            raw_type=str(
                raw_row.get("raw_type") if raw_row.get("raw_type") is not None else raw_type
            ),
            raw_fc=str(raw_row.get("raw_fc") if raw_row.get("raw_fc") is not None else raw_fc),
            raw_scaling=str(
                raw_row.get("raw_scaling")
                if raw_row.get("raw_scaling") is not None
                else (raw_sf or raw_factor)
            ),
            raw_unit=str(
                raw_row.get("raw_unit") if raw_row.get("raw_unit") is not None else raw_unit
            ),
            raw_access=str(
                raw_row.get("raw_access")
                if raw_row.get("raw_access") is not None
                else (raw_access or raw_action)
            ),
            raw_text_snippet=str(raw_row.get("raw_text_snippet", "") or ""),
            extraction_confidence=conf_val,
            is_ocr=is_ocr,
            needs_review=needs_review,
        )

        tag_attr = (
            TagAttribution(tag=raw_tag, confidence=1.0, evidence="row_tag", source_rule="explicit")
            if raw_tag
            else None
        )
        disposition: IRDisposition = "REVIEW_REQUIRED" if needs_review else "VALIDATED"

        ir_regs.append(
            IRRegister(
                id=f"reg_{idx}_{read_fc}_{addr_int}",
                name=name,
                address=addr_int,
                address_convention_applied=address_convention,  # type: ignore[arg-type]
                register_space=FC_TO_SPACE[read_fc],
                read_fc=read_fc,
                write_fc=write_fc,
                data_type=base_type,
                endianness=endianness,
                register_count=reg_count,
                bit_offset=bit_off,
                bit_width=bit_wid,
                byte_length=byte_len,
                factor=factor_val,
                offset=offset_val,
                scale_factor_ref=sf_ref,
                unit=unit,
                webdyn_action=webdyn_action,
                discovery_role=role,
                discovery_action_code=disc_code,
                is_writable=is_writable,
                is_optional=(webdyn_action == "0"),
                info4=info4,
                tag_attribution=tag_attr,
                disposition=disposition,
                source_fact=source_fact,
            )
        )

    return IRModel(
        ir_schema_version=IR_SCHEMA_VERSION,
        manufacturer=manufacturer or "Manufacturer",
        model=model or "Model",
        category=category or "Inverter",
        protocol=normalize_protocol(protocol),
        forced_write=forced_write,
        transport=transport,
        registers=ir_regs,
        unresolved_rows=unresolved,
    )


def _source_row_identity(src: Mapping[str, Any], address_convention: str) -> tuple[str, str, str]:
    """Compute (fc, address, name) identity key for aligning a source row to compiled CSV rows."""
    if "_compiled_fc" in src and "_compiled_addr" in src and "_compiled_name" in src:
        return (
            str(src["_compiled_fc"]).strip(),
            str(src["_compiled_addr"]).strip(),
            str(src["_compiled_name"]).strip(),
        )
    raw_fc = _pick_field(
        src, "Info1", "RegisterType", "registertype", "Function", "FunctionCode", "FC"
    )
    raw_addr = _pick_field(src, "Info2", "Address", "address")
    raw_name = _pick_field(src, "Name", "name")
    if address_convention != "none" and raw_addr:
        resolved_addr, inferred_fc = resolve_modicon_address_str(raw_addr, address_convention)
        addr_work = resolved_addr
        if not raw_fc and inferred_fc:
            raw_fc = inferred_fc
    else:
        addr_work = raw_addr
    fc_norm = str(determine_info1(raw_fc)) if raw_fc else "3"
    if addr_work and "_" not in addr_work:
        try:
            addr_work = normalize_address_val(addr_work)
        except ValueError:
            addr_work = addr_work.strip()
    else:
        addr_work = addr_work.strip()
    return fc_norm, addr_work, raw_name


def ir_from_csv_text(
    csv_text: str,
    *,
    source_rows: Iterable[Mapping[str, Any]] | None = None,
    scorecard: dict[str, Any] | None = None,
    address_convention: AddressConvention = "none",
    address_convention_provenance: AddressConvention | None = None,
    transport: str = "Modbus",
    sunspec_base_address: int | None = None,
) -> IRModel:
    """Parse compiled 11-column WebdynSunPM CSV text into an IRModel."""
    reader = csv.reader(io.StringIO(csv_text.lstrip("\ufeff"), newline=""), delimiter=";")
    rows = [r for r in reader if r and any(r)]
    if not rows or len(rows[0]) < 4:
        raise ValueError("Invalid WebdynSunPM CSV header")
    header = rows[0]
    protocol = normalize_protocol(header[0])
    category = header[1].strip() or "Inverter"
    manufacturer = header[2].strip() or "Manufacturer"
    model = header[3].strip() or "Model"
    forced_write = header[4].strip() if len(header) > 4 else ""

    source_list = list(source_rows) if source_rows is not None else []
    conv_for_src = address_convention_provenance or address_convention
    exact_queues: defaultdict[tuple[str, str, str], deque[int]] = defaultdict(deque)
    ci_queues: defaultdict[tuple[str, str, str], deque[int]] = defaultdict(deque)
    for s_idx, src in enumerate(source_list):
        s_fc, s_addr, s_name = _source_row_identity(src, conv_for_src)
        exact_queues[(s_fc, s_addr, s_name)].append(s_idx)
        ci_queues[(s_fc, s_addr, s_name.casefold())].append(s_idx)
        if "_compiled_addr" not in src and "_" not in s_addr:
            s_type = _pick_field(src, "Info3", "Type", "type").upper()
            if s_type in {"BITS", "BIT", "BITMAP", "BOOL", "BOOLEAN"}:
                exact_queues[(s_fc, f"{s_addr}_0_16", s_name)].append(s_idx)
                ci_queues[(s_fc, f"{s_addr}_0_16", s_name.casefold())].append(s_idx)

    consumed: set[int] = set()

    def _pop_next(queue: deque[int]) -> int | None:
        while queue:
            cand = queue.popleft()
            if cand not in consumed:
                consumed.add(cand)
                return cand
        return None

    dict_rows: list[dict[str, Any]] = []
    for r in rows[1:]:
        if len(r) < 11:
            continue
        row_fc = r[1].strip()
        row_addr = r[2].strip()
        row_name = r[5].strip()
        item: dict[str, Any] = {
            "Info1": row_fc,
            "Info2": row_addr,
            "Info3": r[3],
            "Info4": r[4],
            "Name": row_name,
            "Tag": r[6],
            "CoefA": r[7],
            "CoefB": r[8],
            "Unit": r[9],
            "Action": r[10],
        }
        match_idx = _pop_next(exact_queues[(row_fc, row_addr, row_name)])
        if match_idx is None:
            match_idx = _pop_next(ci_queues[(row_fc, row_addr, row_name.casefold())])
        if match_idx is not None:
            src = source_list[match_idx]
            for extra_key in (
                "page_number",
                "sheet_name",
                "table_index",
                "cell_range",
                "document_sha256",
                "document_title",
                "source_format",
                "is_ocr",
                "needs_review",
                "extraction_confidence",
                "raw_text_snippet",
                "raw_address",
                "raw_type",
                "raw_fc",
                "raw_scaling",
                "raw_unit",
                "raw_access",
            ):
                if extra_key in src and src[extra_key] is not None:
                    item[extra_key] = src[extra_key]
            raw_addr_s = _pick_field(src, "Info2", "Address", "address")
            if raw_addr_s:
                item.setdefault("raw_address", raw_addr_s)
            raw_type_s = _pick_field(src, "Info3", "Type", "type")
            if raw_type_s:
                item.setdefault("raw_type", raw_type_s)
            raw_fc_s = _pick_field(
                src, "Info1", "RegisterType", "registertype", "Function", "FunctionCode", "FC"
            )
            if raw_fc_s:
                item.setdefault("raw_fc", raw_fc_s)
            raw_scale_s = _pick_field(src, "ScaleFactor", "scalefactor") or _pick_field(
                src, "CoefA", "Factor", "factor"
            )
            if raw_scale_s:
                item.setdefault("raw_scaling", raw_scale_s)
            raw_unit_s = _pick_field(src, "Unit", "unit")
            if raw_unit_s:
                item.setdefault("raw_unit", raw_unit_s)
            raw_acc_s = _pick_field(src, "ReadWrite", "Access", "access", "Action", "action")
            if raw_acc_s:
                item.setdefault("raw_access", raw_acc_s)
        dict_rows.append(item)

    ir = ir_from_extracted_rows(
        dict_rows,
        manufacturer=manufacturer,
        model=model,
        category=category,
        protocol=protocol,
        forced_write=forced_write,
        transport=transport,
        address_convention=address_convention,
        canonicalize_units=False,
        extract_units_from_name=False,
        source_format="webdyn_csv",
    )
    if address_convention_provenance is not None:
        ir.registers = [
            reg.model_copy(update={"address_convention_applied": address_convention_provenance})
            for reg in ir.registers
        ]
    ir.quality_scorecard = scorecard
    ir.sunspec_base_address = sunspec_base_address
    return ir


def ir_to_webdyn_rows(ir_model: IRModel) -> list[dict[str, str]]:
    """Lower an IRModel into 11-column WebdynSunPM row dictionaries."""
    out: list[dict[str, str]] = []
    for reg in ir_model.registers:
        coef_a, coef_b = calculate_coefficients(
            repr(reg.factor), repr(reg.offset), "0", reject_invalid=True
        )
        out.append(
            {
                "Info1": str(reg.read_fc),
                "Info2": reg.webdyn_address(),
                "Info3": reg.webdyn_type(),
                "Info4": reg.info4,
                "Name": reg.name,
                "Tag": reg.tag,
                "CoefA": coef_a,
                "CoefB": coef_b,
                "Unit": reg.unit,
                "Action": reg.webdyn_action,
            }
        )
    return out


def ir_from_canonical_model(canonical: CanonicalEquipmentModel) -> IRModel:
    """Lossless adapter: CanonicalEquipmentModel (discovery) -> IRModel (IR v3)."""
    ir_regs: list[IRRegister] = []
    for reg in canonical.registers:
        ir_type = DISCOVERY_TYPE_TO_IR[reg.data_type]
        endianness = DISCOVERY_TO_ENDIANNESS[reg.endianness]

        bit_offset: int | None = None
        bit_width: int | None = None
        bitfields: dict[str, int] | None = None
        if reg.bit_allocations:
            if "bit_offset" in reg.bit_allocations and "bit_width" in reg.bit_allocations:
                bit_offset = reg.bit_allocations["bit_offset"]
                bit_width = reg.bit_allocations["bit_width"]
            else:
                bitfields = dict(reg.bit_allocations)

        byte_length: int | None = None
        if reg.data_type == RegisterDataType.STRING:
            byte_length = max(2, reg.register_count * 2)

        tag_val = reg.canonical_sunpm_tag or ""
        is_cmd = tag_val.startswith("CMD_")

        # Exact Action semantics translation per SPEC.md §2.1:
        # is_writable + CMD_ <-> "1", action_code=1 <-> "9", action_code=3 <-> "8",
        # action_code in (2, 4) <-> "4" (writable non-CMD param -> "1", writable meas -> "2").
        if reg.is_writable:
            if is_cmd:
                webdyn_action = "1"
                role: DiscoveryRole = "command"
            elif reg.action_code == 3:
                webdyn_action = "1"
                role = "param"
            elif reg.action_code == 1:
                webdyn_action = "1"
                role = "alarm"
            elif reg.action_code == 2:
                webdyn_action = "2"
                role = "event"
            else:
                webdyn_action = "2"
                role = "measurement"
        else:
            role = DISCOVERY_ACTION_TO_ROLE.get(reg.action_code, "measurement")
            webdyn_action = {
                1: "9",
                2: "4",
                3: "8",
                4: "4",
            }.get(reg.action_code, "4")

        addr_conv: AddressConvention = (
            reg.address_base_provenance  # type: ignore[assignment]
            if reg.address_base_provenance
            in {
                "none",
                "auto",
                "modicon5",
                "modicon6",
                "one_based",
                "documented_0_based",
                "inferred_1_based",
            }
            else "documented_0_based"
        )

        src_fact: SourceFact | None = None
        if reg.provenance is not None:
            src_fact = SourceFact(
                document_sha256=reg.provenance.document_sha256,
                document_title=reg.provenance.document_title,
                page_number=reg.provenance.page_number,
                table_index=reg.provenance.table_index,
                sheet_name=reg.provenance.sheet_name,
                cell_range=reg.provenance.cell_range,
                raw_text_snippet=reg.provenance.raw_text_snippet,
                extraction_confidence=reg.provenance.extraction_confidence,
            )

        tag_attr = (
            TagAttribution(
                tag=tag_val,
                confidence=1.0,
                evidence="canonical_sunpm_tag",
                source_rule="discovery_canonical",
            )
            if tag_val
            else None
        )

        ir_regs.append(
            IRRegister(
                id=reg.id,
                name=reg.name,
                address=reg.address,
                address_convention_applied=addr_conv,
                register_space=reg.register_space.value,
                read_fc=reg.read_fc,
                write_fc=reg.write_fc,
                data_type=ir_type,
                endianness=endianness,
                register_count=reg.register_count,
                bit_offset=bit_offset,
                bit_width=bit_width,
                byte_length=byte_length,
                factor=reg.factor,
                offset=reg.offset,
                unit=reg.unit,
                webdyn_action=webdyn_action,
                discovery_role=role,
                discovery_action_code=reg.action_code,
                is_writable=reg.is_writable,
                is_optional=reg.is_optional,
                tag_attribution=tag_attr,
                bitfields=bitfields,
                sentinels=list(reg.sentinels),
                hardware_revisions=list(canonical.hardware_revisions),
                supported_firmwares=list(canonical.supported_firmwares),
                disposition="VALIDATED",
                source_fact=src_fact,
            )
        )

    transport_val = (
        canonical.transport.value
        if hasattr(canonical.transport, "value")
        else str(canonical.transport)
    )
    return IRModel(
        ir_schema_version=IR_SCHEMA_VERSION,
        manufacturer=canonical.manufacturer,
        model=canonical.model,
        category=canonical.category,
        protocol=normalize_protocol(transport_val),
        transport=transport_val,
        hardware_revisions=list(canonical.hardware_revisions),
        supported_firmwares=list(canonical.supported_firmwares),
        sunspec_base_address=canonical.sunspec_base_address,
        registers=ir_regs,
        unresolved_rows=list(canonical.unresolved_rows),
    )


def canonical_model_from_ir(ir_model: IRModel) -> CanonicalEquipmentModel:
    """Lossless adapter: IRModel (IR v3) -> CanonicalEquipmentModel (discovery)."""
    canon_regs: list[CanonicalRegisterRecord] = []
    for reg in ir_model.registers:
        if reg.data_type.startswith("STR") and reg.data_type != "STRING":
            canon_type = RegisterDataType.STRING
        else:
            canon_type = IR_TYPE_TO_DISCOVERY.get(reg.data_type, RegisterDataType.U16)

        endianness = ENDIANNESS_TO_DISCOVERY[reg.endianness]

        bit_alloc: dict[str, int] | None = None
        if reg.bitfields:
            bit_alloc = dict(reg.bitfields)
        elif reg.bit_offset is not None and reg.bit_width is not None:
            bit_alloc = {"bit_offset": reg.bit_offset, "bit_width": reg.bit_width}

        if reg.discovery_action_code is not None:
            action_code = reg.discovery_action_code
        else:
            action_code = ROLE_TO_DISCOVERY_ACTION.get(reg.discovery_role, 4)

        prov: ProvenanceRecord | None = None
        if reg.source_fact is not None:
            prov = ProvenanceRecord(
                document_sha256=reg.source_fact.document_sha256,
                document_title=reg.source_fact.document_title,
                page_number=reg.source_fact.page_number,
                table_index=reg.source_fact.table_index,
                sheet_name=reg.source_fact.sheet_name,
                cell_range=reg.source_fact.cell_range,
                raw_text_snippet=reg.source_fact.raw_text_snippet,
                extraction_confidence=reg.source_fact.extraction_confidence,
            )

        canon_regs.append(
            CanonicalRegisterRecord(
                id=reg.id,
                name=reg.name,
                address=reg.address,
                address_base_provenance=reg.address_convention_applied,
                register_space=RegisterSpace(reg.register_space),
                read_fc=reg.read_fc,
                write_fc=reg.write_fc,
                data_type=canon_type,
                register_count=reg.register_count,
                endianness=endianness,
                factor=reg.factor,
                offset=reg.offset,
                unit=reg.unit,
                canonical_sunpm_tag=reg.tag or None,
                action_code=action_code,
                is_writable=reg.is_writable,
                is_optional=reg.is_optional or (reg.webdyn_action == "0"),
                sentinels=list(reg.sentinels),
                bit_allocations=bit_alloc,
                provenance=prov,
            )
        )

    transport_enum = ProtocolTransport.MODBUS
    for member in ProtocolTransport:
        if member.value == ir_model.transport:
            transport_enum = member
            break

    return CanonicalEquipmentModel(
        manufacturer=ir_model.manufacturer,
        model=ir_model.model,
        hardware_revisions=list(ir_model.hardware_revisions),
        supported_firmwares=list(ir_model.supported_firmwares),
        transport=transport_enum,
        category=ir_model.category,
        registers=canon_regs,
        sunspec_base_address=ir_model.sunspec_base_address,
        total_registers=len(canon_regs),
        unresolved_rows=list(ir_model.unresolved_rows),
    )


__all__ = [
    "DISCOVERY_ACTION_TO_ROLE",
    "DISCOVERY_TO_ENDIANNESS",
    "DISCOVERY_TYPE_TO_IR",
    "ENDIANNESS_TO_DISCOVERY",
    "FC_TO_SPACE",
    "IRModel",
    "IRRegister",
    "IR_SCHEMA_VERSION",
    "IR_TYPE_TO_DISCOVERY",
    "ROLE_TO_DISCOVERY_ACTION",
    "ROLE_TO_WEBDYN_ACTION",
    "SPACE_TO_FC",
    "SourceFact",
    "TagAttribution",
    "WEBDYN_ACTION_TO_ROLE",
    "canonical_model_from_ir",
    "ir_from_canonical_model",
    "ir_from_csv_text",
    "ir_from_extracted_rows",
    "ir_to_webdyn_rows",
    "load_ir_schema_v3",
    "validate_ir_schema",
]
