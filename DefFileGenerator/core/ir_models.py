"""IR v3 Pydantic models: SourceFact, TagAttribution, IRRegister, IRModel."""

from __future__ import annotations

import json
import math
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field, model_validator

from DefFileGenerator.core.ir_types import (
    _EXPECTED_WORD_COUNTS,
    _VALID_IR_DATA_TYPE_RE,
    FC_TO_SPACE,
    IR_SCHEMA_VERSION,
    AddressConvention,
    DiscoveryRole,
    IRDisposition,
    IREndianness,
    IRRegisterSpace,
    StrictFloat,
    StrictInt,
)
from DefFileGenerator.core.models import (
    ALLOWED_ACTIONS,
    MAX_MODBUS_ADDRESS,
    MIN_MODBUS_ADDRESS,
)
from DefFileGenerator.core.protocol_intel import (
    apply_byte_order,
)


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
        from DefFileGenerator.core.ir_schema import validate_ir_schema

        errors = validate_ir_schema(payload)
        if errors:
            raise ValueError(f"IR v3 schema validation failed: {'; '.join(errors)}")
        return cls.model_validate(payload)
