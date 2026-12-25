"""Semantic SunPM tagging, dataset knowledge training, and definition auditing."""

from __future__ import annotations

from .auditor import (
    DefinitionAuditIssue,
    DefinitionAuditReport,
    audit_definition_file,
    audit_definitions_directory,
    auto_fix_definition_file,
    enrich_definition_file,
    enrich_definition_rows,
)
from .metrology import MetrologyValidationResult, validate_tag_metrology
from .rules import (
    infer_action_code,
    infer_sunpm_tag,
    infer_sunpm_tag_explained,
    parse_function_code_from_text,
)
from .tags import (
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
from .trainer import get_active_knowledge, train_knowledge_from_definitions

__all__ = [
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
