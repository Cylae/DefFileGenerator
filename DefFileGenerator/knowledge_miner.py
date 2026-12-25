#!/usr/bin/env python3
"""
Modbus Knowledge Base & Semantic Learning Module (Facade).

Delegates to `DefFileGenerator.semantics.*` while preserving full backward
compatibility for all imports and monkeypatch hooks.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from DefFileGenerator.semantics.auditor import (
    DefinitionAuditIssue,
    DefinitionAuditReport,
)
from DefFileGenerator.semantics.auditor import (
    audit_definition_file as _sem_audit_definition_file,
)
from DefFileGenerator.semantics.auditor import (
    audit_definitions_directory as _sem_audit_definitions_directory,
)
from DefFileGenerator.semantics.auditor import (
    auto_fix_definition_file as _sem_auto_fix_definition_file,
)
from DefFileGenerator.semantics.auditor import (
    enrich_definition_file as _sem_enrich_definition_file,
)
from DefFileGenerator.semantics.auditor import (
    enrich_definition_rows as _sem_enrich_definition_rows,
)
from DefFileGenerator.semantics.metrology import (
    MetrologyValidationResult,
    validate_tag_metrology,
)
from DefFileGenerator.semantics.rules import (
    infer_action_code,
    parse_function_code_from_text,
)
from DefFileGenerator.semantics.rules import (
    infer_sunpm_tag as _sem_infer_sunpm_tag,
)
from DefFileGenerator.semantics.rules import (
    infer_sunpm_tag_explained as _sem_infer_sunpm_tag_explained,
)
from DefFileGenerator.semantics.tags import (
    DEFAULT_DATASET_PATH,
    DEFAULT_EQUIPEMENTIERS_DIR,
    SUNPM_CANONICAL_TAGS,
    SUNPM_LEGACY_TO_CANONICAL,
    TAG_MATCHERS,
    DatasetKnowledge,
    TagAttribution,
    clean_variable_key,
    infer_webdyn_tag,
    is_canonical_sunpm_tag,
    load_dataset_knowledge,
    normalize_multilingual_text,
    normalize_tag_to_sunpm,
)
from DefFileGenerator.semantics.trainer import (
    train_knowledge_from_definitions as _sem_train_knowledge_from_definitions,
)

ACTIVE_KNOWLEDGE: DatasetKnowledge | None = None


def train_knowledge_from_definitions(
    directories: list[str | Path] | str | Path | None = None,
    auto_activate: bool = True,
    force_retrain: bool = False,
    recursive: bool = True,
    include_excel: bool = False,
    include_ini: bool = False,
    include_xml: bool = False,
) -> DatasetKnowledge:
    global ACTIVE_KNOWLEDGE
    if ACTIVE_KNOWLEDGE is not None and not force_retrain and directories is None:
        return ACTIVE_KNOWLEDGE
    kb = _sem_train_knowledge_from_definitions(
        directories=directories,
        auto_activate=auto_activate,
        force_retrain=force_retrain,
        recursive=recursive,
        include_excel=include_excel,
        include_ini=include_ini,
        include_xml=include_xml,
        load_fn=load_dataset_knowledge,
    )
    if auto_activate:
        ACTIVE_KNOWLEDGE = kb
    return kb


def get_active_knowledge() -> DatasetKnowledge:
    global ACTIVE_KNOWLEDGE
    from DefFileGenerator.semantics.trainer import _KNOWLEDGE_LOCK

    with _KNOWLEDGE_LOCK:
        if ACTIVE_KNOWLEDGE is None:
            ACTIVE_KNOWLEDGE = load_dataset_knowledge()
            if ACTIVE_KNOWLEDGE is None:
                ACTIVE_KNOWLEDGE = train_knowledge_from_definitions(auto_activate=False)
        return ACTIVE_KNOWLEDGE


def infer_sunpm_tag_explained(
    variable_name: str | None,
    existing_tag: str | None = "",
    equipment_type: str | None = "Inverter",
    normalize_existing: bool = True,
    use_learned_dataset: bool = True,
    knowledge: DatasetKnowledge | None = None,
    *,
    unit: str | None = "",
    dtype: str | None = "",
    fc: str | int | None = "",
    action: str | int | None = "",
) -> TagAttribution:
    return _sem_infer_sunpm_tag_explained(
        variable_name=variable_name,
        existing_tag=existing_tag,
        equipment_type=equipment_type,
        normalize_existing=normalize_existing,
        use_learned_dataset=use_learned_dataset,
        knowledge=knowledge,
        unit=unit,
        dtype=dtype,
        fc=fc,
        action=action,
        get_active_knowledge_fn=get_active_knowledge,
    )


def infer_sunpm_tag(
    variable_name: str | None,
    existing_tag: str | None = "",
    equipment_type: str | None = "Inverter",
    normalize_existing: bool = True,
    use_learned_dataset: bool = True,
    knowledge: DatasetKnowledge | None = None,
    *,
    unit: str | None = "",
    dtype: str | None = "",
    fc: str | int | None = "",
    action: str | int | None = "",
) -> str:
    return _sem_infer_sunpm_tag(
        variable_name=variable_name,
        existing_tag=existing_tag,
        equipment_type=equipment_type,
        normalize_existing=normalize_existing,
        use_learned_dataset=use_learned_dataset,
        knowledge=knowledge,
        unit=unit,
        dtype=dtype,
        fc=fc,
        action=action,
        get_active_knowledge_fn=get_active_knowledge,
    )


def enrich_definition_rows(
    rows: list[dict[str, Any]],
    equipment_type: str = "Inverter",
    overwrite_existing: bool = False,
    normalize_legacy: bool = True,
) -> int:
    return _sem_enrich_definition_rows(
        rows,
        equipment_type=equipment_type,
        overwrite_existing=overwrite_existing,
        normalize_legacy=normalize_legacy,
        infer_fn=infer_sunpm_tag,
    )


def enrich_definition_file(
    input_path: str,
    output_path: str | None = None,
    equipment_type: str = "",
    overwrite_existing: bool = False,
    normalize_legacy: bool = True,
) -> int:
    return _sem_enrich_definition_file(
        input_path,
        output_path=output_path,
        equipment_type=equipment_type,
        overwrite_existing=overwrite_existing,
        normalize_legacy=normalize_legacy,
        infer_fn=infer_sunpm_tag,
    )


def audit_definition_file(
    filepath: str | Path,
    strict_overlap: bool = False,
    strict_actions: bool = False,
    knowledge: DatasetKnowledge | None = None,
) -> DefinitionAuditReport:
    return _sem_audit_definition_file(
        filepath,
        strict_overlap=strict_overlap,
        strict_actions=strict_actions,
        knowledge=knowledge,
    )


def audit_definitions_directory(
    directory: str | Path,
    strict_overlap: bool = False,
    strict_actions: bool = False,
    knowledge: DatasetKnowledge | None = None,
) -> dict[str, DefinitionAuditReport]:
    return _sem_audit_definitions_directory(
        directory,
        strict_overlap=strict_overlap,
        strict_actions=strict_actions,
        knowledge=knowledge,
        infer_fn=infer_sunpm_tag,
    )


def auto_fix_definition_file(
    input_path: str | Path,
    output_path: str | Path | None = None,
    auto_tag: bool = True,
    normalize_legacy: bool = True,
    deduplicate: bool = True,
) -> dict[str, int]:
    return _sem_auto_fix_definition_file(
        input_path,
        output_path=output_path,
        auto_tag=auto_tag,
        normalize_legacy=normalize_legacy,
        deduplicate=deduplicate,
        infer_fn=infer_sunpm_tag,
    )


__all__ = [
    "ACTIVE_KNOWLEDGE",
    "DEFAULT_DATASET_PATH",
    "DEFAULT_EQUIPEMENTIERS_DIR",
    "DatasetKnowledge",
    "DefinitionAuditIssue",
    "DefinitionAuditReport",
    "MetrologyValidationResult",
    "SUNPM_CANONICAL_TAGS",
    "SUNPM_LEGACY_TO_CANONICAL",
    "TAG_MATCHERS",
    "TagAttribution",
    "audit_definition_file",
    "audit_definitions_directory",
    "auto_fix_definition_file",
    "clean_variable_key",
    "enrich_definition_file",
    "enrich_definition_rows",
    "get_active_knowledge",
    "infer_action_code",
    "infer_sunpm_tag",
    "infer_sunpm_tag_explained",
    "infer_webdyn_tag",
    "is_canonical_sunpm_tag",
    "load_dataset_knowledge",
    "normalize_multilingual_text",
    "normalize_tag_to_sunpm",
    "parse_function_code_from_text",
    "train_knowledge_from_definitions",
    "validate_tag_metrology",
]
