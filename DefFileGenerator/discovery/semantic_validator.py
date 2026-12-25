"""
Semantic Validator for Autonomous Modbus Discovery.
Validates intermediate CanonicalEquipmentModel against the 5 Apollo Pillars,
detects multi-register overlaps, checks address ranges, and assigns acceptance status.
"""

from __future__ import annotations

import logging
import math

from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    CanonicalRegisterRecord,
    ValidationOutcome,
    ValidationStatus,
)

logger = logging.getLogger(__name__)


class SemanticValidator:
    """Evaluates canonical models against Modbus industrial domain invariants."""

    def validate(self, model: CanonicalEquipmentModel) -> ValidationOutcome:
        blocking_issues: list[str] = []
        warnings: list[str] = []

        # Pillar 1: Mandatory metadata
        pillar_naming = bool(model.manufacturer.strip() and model.model.strip())
        if not pillar_naming:
            blocking_issues.append("Missing manufacturer or model identifier")

        # Pillar 2: Addressing bounds and overlap detection
        pillar_addressing = True
        occupied_spans: dict[int, tuple[int, int, str]] = {}
        single_word_at_addr: dict[tuple[int, int], list[CanonicalRegisterRecord]] = {}
        ordered = sorted(model.registers, key=lambda reg: (reg.read_fc, reg.address))

        for reg in ordered:
            start_addr = reg.address
            end_addr = start_addr + reg.register_count - 1
            if start_addr < 0 or end_addr > 65535:
                blocking_issues.append(
                    f"Register '{reg.name}' span [{start_addr}..{end_addr}] out of 0-65535 range"
                )
                pillar_addressing = False

            previous = occupied_spans.get(reg.read_fc)
            if previous is not None:
                prev_start, prev_end, prev_name = previous
                if start_addr <= prev_end:
                    if start_addr == end_addr == prev_start == prev_end:
                        priors = single_word_at_addr.get((reg.read_fc, start_addr), [])
                        for prior in priors:
                            disjoint_bits = bool(
                                reg.bit_allocations
                                and prior.bit_allocations
                                and set(reg.bit_allocations.values()).isdisjoint(
                                    set(prior.bit_allocations.values())
                                )
                            )
                            if not disjoint_bits:
                                blocking_issues.append(
                                    f"Duplicate single-word register in FC{reg.read_fc:02} at "
                                    f"address {start_addr} between '{reg.name}' and '{prior.name}' "
                                    "without disjoint bit_allocations"
                                )
                                pillar_addressing = False
                                break
                    else:
                        blocking_issues.append(
                            f"Illegal address overlap in FC{reg.read_fc:02} between '{reg.name}' "
                            f"[{start_addr}..{end_addr}] and '{prev_name}' [{prev_start}..{prev_end}]"
                        )
                        pillar_addressing = False

            if start_addr == end_addr:
                single_word_at_addr.setdefault((reg.read_fc, start_addr), []).append(reg)

            if previous is None or end_addr > previous[1]:
                occupied_spans[reg.read_fc] = (start_addr, end_addr, reg.name)

        # Pillar 3: Function code, Action code & Scaling validation
        pillar_fc = True
        pillar_action = True
        for reg in model.registers:
            if reg.read_fc not in (1, 2, 3, 4):
                blocking_issues.append(f"Invalid read function code {reg.read_fc} for '{reg.name}'")
                pillar_fc = False
            if reg.action_code not in (1, 2, 3, 4):
                blocking_issues.append(f"Invalid action code {reg.action_code} for '{reg.name}'")
                pillar_action = False
            if not math.isfinite(reg.factor) or reg.factor == 0:
                blocking_issues.append(f"Invalid scaling factor {reg.factor!r} for '{reg.name}'")
                pillar_action = False
            if not math.isfinite(reg.offset):
                blocking_issues.append(f"Invalid offset {reg.offset!r} for '{reg.name}'")
                pillar_action = False

        # Pillar 4: Telemetry completeness
        pillar_tags = True
        if len(model.registers) == 0:
            blocking_issues.append("Model contains zero registers")
            pillar_tags = False

        pillar_statuses = {
            "naming": pillar_naming,
            "addressing": pillar_addressing,
            "function_codes": pillar_fc,
            "action_codes": pillar_action,
            "telemetry": pillar_tags,
        }

        reconciliation = {
            "total_registers": len(model.registers),
            "unresolved_rows": len(model.unresolved_rows),
            "blocking_issues": len(blocking_issues),
            "warnings": len(warnings),
        }

        # Status assignment
        if not all(pillar_statuses.values()) or blocking_issues:
            status = ValidationStatus.FAILED_VALIDATION
        elif len(model.unresolved_rows) > 0:
            status = ValidationStatus.REVIEW_REQUIRED
        else:
            status = ValidationStatus.VALIDATED_OFFLINE

        return ValidationOutcome(
            status=status,
            pillar_statuses=pillar_statuses,
            blocking_issues=blocking_issues,
            warnings=warnings,
            reconciliation=reconciliation,
        )
