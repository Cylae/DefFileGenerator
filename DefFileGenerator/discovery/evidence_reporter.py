"""
Evidence Reporter for Autonomous Modbus Discovery.
Generates verifiable, immutable markdown and JSON evidence ledgers
documenting cryptographic SHA-256 hashes, source URLs, disposition reconciliation,
and property-level citations.
"""

from __future__ import annotations

import datetime
from typing import Any

from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    DispositionLedger,
    DocumentCandidate,
    FetchResult,
    ValidationOutcome,
)


class EvidenceReporter:
    """Builds cryptographic traceability ledgers for generated definitions."""

    def generate_json_ledger(
        self,
        model: CanonicalEquipmentModel,
        document_candidate: DocumentCandidate,
        fetch_result: FetchResult,
        validation: ValidationOutcome,
        *,
        reconciliation_ledger: DispositionLedger | None = None,
        generated_at: str | None = None,
    ) -> dict[str, Any]:
        """Builds a structured JSON-serializable evidence and disposition ledger."""
        ledger = reconciliation_ledger or validation.disposition_ledger
        counts = (
            ledger.as_counts_dict()
            if ledger is not None
            else {
                "CONVERTED": validation.reconciliation.get("CONVERTED", len(model.registers)),
                "SKIPPED_RESERVED": validation.reconciliation.get("SKIPPED_RESERVED", 0),
                "REVIEW_REQUIRED": validation.reconciliation.get(
                    "REVIEW_REQUIRED", len(model.unresolved_rows)
                ),
                "FAILED_EXTRACTION": validation.reconciliation.get("FAILED_EXTRACTION", 0),
                "CANCELLED": validation.reconciliation.get("CANCELLED", 0),
            }
        )
        total_extracted = (
            ledger.total_extracted
            if ledger is not None
            else validation.reconciliation.get("total_extracted", sum(counts.values()))
        )
        invariant_ok = total_extracted == sum(counts.values())
        return {
            "timestamp_utc": generated_at or datetime.datetime.now(datetime.UTC).isoformat(),
            "manufacturer": model.manufacturer,
            "model": model.model,
            "category": model.category,
            "transport": model.transport.value,
            "hardware_revisions": list(model.hardware_revisions),
            "supported_firmwares": list(model.supported_firmwares),
            "status": validation.status.value,
            "source": {
                "source_url": document_candidate.source_url,
                "final_url": fetch_result.final_url,
                "publisher": document_candidate.publisher,
                "is_official_manufacturer": document_candidate.is_official_manufacturer,
                "sha256": fetch_result.sha256,
                "content_type": fetch_result.content_type,
                "payload_bytes": len(fetch_result.file_bytes or b""),
            },
            "pillar_statuses": dict(validation.pillar_statuses),
            "reconciliation": {
                "total_extracted": total_extracted,
                "dispositions": counts,
                "invariant_valid": invariant_ok,
                "total_registers": len(model.registers),
                "unresolved_rows": len(model.unresolved_rows),
            },
            "blocking_issues": list(validation.blocking_issues),
            "warnings": list(validation.warnings),
            "citations": [
                {
                    "address": reg.address,
                    "name": reg.name,
                    "data_type": reg.data_type.value,
                    "factor": reg.factor,
                    "unit": reg.unit,
                    "page_number": reg.provenance.page_number if reg.provenance else None,
                    "table_index": reg.provenance.table_index if reg.provenance else None,
                    "sheet_name": reg.provenance.sheet_name if reg.provenance else None,
                }
                for reg in model.registers[:20]
            ],
        }

    def generate_markdown_report(
        self,
        model: CanonicalEquipmentModel,
        document_candidate: DocumentCandidate,
        fetch_result: FetchResult,
        validation: ValidationOutcome,
        *,
        reconciliation_ledger: DispositionLedger | None = None,
        generated_at: str | None = None,
    ) -> str:
        timestamp_utc = generated_at or datetime.datetime.now(datetime.UTC).isoformat()
        total_regs = len(model.registers)
        ledger = reconciliation_ledger or validation.disposition_ledger

        md_lines = [
            "# Modbus discovery evidence report",
            f"**Generation Timestamp (UTC)**: `{timestamp_utc}`  ",
            f"**Equipment Identity**: `{model.manufacturer}` - `{model.model}`  ",
            f"**Equipment Category**: `{model.category}`  ",
            f"**Target Protocol**: `{model.transport.value}`  ",
            f"**Acceptance Status**: **`{validation.status.value}`**  ",
            "",
            "---",
            "",
            "## 1. Cryptographic Provenance & Source Identity",
            f"- **Source URL**: `{document_candidate.source_url}`",
            f"- **Final Retrieved URL**: `{fetch_result.final_url}`",
            f"- **Publisher / Authority**: `{document_candidate.publisher}` (Official: `{document_candidate.is_official_manufacturer}`)",
            f"- **Document SHA-256**: `{fetch_result.sha256}`",
            f"- **Content-Type**: `{fetch_result.content_type}`",
            f"- **Payload Size**: `{len(fetch_result.file_bytes or b'') / 1024:.2f} KB`",
            "",
            "---",
            "",
            "## 2. Five Apollo Pillars Compliance",
            "| Apollo Pillar | Status | Detail |",
            "| :--- | :--- | :--- |",
        ]

        for pillar_name, passed in validation.pillar_statuses.items():
            badge = "✅ PASS" if passed else "❌ FAIL"
            detail = (
                "Verified against domain invariants" if passed else "Failed domain invariant checks"
            )
            md_lines.append(f"| **Pillar: {pillar_name.capitalize()}** | {badge} | {detail} |")

        if ledger is not None:
            counts = ledger.as_counts_dict()
            total_extracted = ledger.total_extracted
            invariant_ok = ledger.verify_invariant()
        else:
            counts = {
                "CONVERTED": validation.reconciliation.get("CONVERTED", total_regs),
                "SKIPPED_RESERVED": validation.reconciliation.get("SKIPPED_RESERVED", 0),
                "REVIEW_REQUIRED": validation.reconciliation.get(
                    "REVIEW_REQUIRED", len(model.unresolved_rows)
                ),
                "FAILED_EXTRACTION": validation.reconciliation.get("FAILED_EXTRACTION", 0),
                "CANCELLED": validation.reconciliation.get("CANCELLED", 0),
            }
            total_extracted = validation.reconciliation.get("total_extracted", sum(counts.values()))
            invariant_ok = total_extracted == sum(counts.values())

        md_lines.extend(
            [
                "",
                "---",
                "",
                "## 3. Register Reconciliation & Metrics",
                f"- **Total Extracted Input Rows**: `{total_extracted}`",
                f"- **Total Extracted & Normalized Registers**: `{total_regs}`",
                f"- **Unresolved Extraction Regions**: `{len(model.unresolved_rows)}`",
                f"- **Disposition Invariant (`total_extracted == sum(dispositions)`)**: `{'PASS' if invariant_ok else 'FAIL'}`",
                f"- **Blocking Issues**: `{len(validation.blocking_issues)}`",
                f"- **Warnings**: `{len(validation.warnings)}`",
                "",
                "### Disposition Reconciliation Ledger",
                "| Disposition | Row Count |",
                "| :--- | :--- |",
                f"| `CONVERTED` | `{counts['CONVERTED']}` |",
                f"| `SKIPPED_RESERVED` | `{counts['SKIPPED_RESERVED']}` |",
                f"| `REVIEW_REQUIRED` | `{counts['REVIEW_REQUIRED']}` |",
                f"| `FAILED_EXTRACTION` | `{counts['FAILED_EXTRACTION']}` |",
                f"| `CANCELLED` | `{counts['CANCELLED']}` |",
                "",
                "### Sample Register Traceability Citations (Top 5)",
                "| Address | Variable Name | Type | Scaling | Unit | Provenance |",
                "| :--- | :--- | :--- | :--- | :--- | :--- |",
            ]
        )

        def _esc_md(val: object) -> str:
            return (
                str(val)
                .replace("|", "\\|")
                .replace("`", "\\`")
                .replace("\r", " ")
                .replace("\n", " ")
            )

        for reg in model.registers[:5]:
            prov = reg.provenance
            prov_text = f"Page {prov.page_number}, Table {prov.table_index}" if prov else "Inferred"
            md_lines.append(
                f"| `{_esc_md(reg.address)}` | `{_esc_md(reg.name)}` | `{_esc_md(reg.data_type.value)}` | `{reg.factor:.6f}` | `{_esc_md(reg.unit)}` | {_esc_md(prov_text)} |"
            )

        md_lines.extend(
            [
                "",
                "---",
                "*Checks recorded here were performed offline on the extracted data.*",
            ]
        )

        return "\n".join(md_lines)
