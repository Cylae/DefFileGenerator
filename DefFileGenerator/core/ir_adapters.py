"""Lossless adapters between IR v3 and CanonicalEquipmentModel."""

from __future__ import annotations

from DefFileGenerator.core.ir_models import IRModel, IRRegister, SourceFact, TagAttribution
from DefFileGenerator.core.ir_types import (
    DISCOVERY_ACTION_TO_ROLE,
    DISCOVERY_TO_ENDIANNESS,
    DISCOVERY_TYPE_TO_IR,
    ENDIANNESS_TO_DISCOVERY,
    IR_SCHEMA_VERSION,
    IR_TYPE_TO_DISCOVERY,
    ROLE_TO_DISCOVERY_ACTION,
    AddressConvention,
    DiscoveryRole,
)
from DefFileGenerator.core.sanitization import (
    normalize_protocol,
)
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    CanonicalRegisterRecord,
    ProtocolTransport,
    ProvenanceRecord,
    RegisterDataType,
    RegisterSpace,
)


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
