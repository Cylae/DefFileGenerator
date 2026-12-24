#!/usr/bin/env python3
"""Modular CLI package for DefFileGenerator."""

from __future__ import annotations

from .commands_catalog import (
    catalog_command,
    commit_command,
    consolidate_command,
    diff_command,
    discover_command,
    duplicates_command,
    history_command,
    report_command,
    restore_command,
)
from .commands_convert import (
    _batch_destinations,
    _conversion_sunspec,
    _convert_single_doc,
    _perform_extraction,
    _plan_sunspec,
    batch_command,
    batch_process_file,
    compile_command,
    extract_command,
    generate_command,
    run_command,
)
from .commands_quality import (
    audit_command,
    tag_command,
    train_command,
    validate_command,
)
from .metadata import (
    _VERSION_LOCK,
    ALLOWED_EXTENSIONS,
    KNOWN_MANUFACTURERS,
    RE_SLUGIFY,
    _get_default_output,
    _guard_source_output,
    infer_metadata_from_filename,
    setup_logging,
)
from .parser import _run_cli, main

__all__ = [
    "ALLOWED_EXTENSIONS",
    "KNOWN_MANUFACTURERS",
    "RE_SLUGIFY",
    "_VERSION_LOCK",
    "_batch_destinations",
    "_conversion_sunspec",
    "_convert_single_doc",
    "_get_default_output",
    "_guard_source_output",
    "_perform_extraction",
    "_plan_sunspec",
    "_run_cli",
    "audit_command",
    "batch_command",
    "batch_process_file",
    "catalog_command",
    "commit_command",
    "compile_command",
    "consolidate_command",
    "diff_command",
    "discover_command",
    "duplicates_command",
    "extract_command",
    "generate_command",
    "history_command",
    "infer_metadata_from_filename",
    "main",
    "report_command",
    "restore_command",
    "run_command",
    "setup_logging",
    "tag_command",
    "train_command",
    "validate_command",
]
