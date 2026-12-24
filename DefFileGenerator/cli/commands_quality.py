#!/usr/bin/env python3
"""Quality and semantics CLI commands: validate, tag, audit, and train."""

from __future__ import annotations

import argparse
import json
import logging
import os
import sys
from pathlib import Path
from typing import Any

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import OutputPaths, iter_definition_csvs, staged_text_output


def validate_command(args: argparse.Namespace) -> None:
    """
    Subcommand handler for 'validate': audits a Webdyn definition CSV file.

    Args:
        args: Parsed command line arguments.
    """
    input_file = getattr(args, "input_file", None)
    if not input_file or not os.path.exists(input_file):
        logging.error(f"File not found: {input_file}")
        sys.exit(1)

    generator = Generator()
    strict = not getattr(args, "lenient", False)
    report = generator.validate_csv_detailed(input_file, strict=strict)
    if getattr(args, "events", None) is not None:
        args.events.extend(vars(issue) for issue in report.issues)
    if report.is_valid:
        logging.info(f"Validation successful: {input_file}")
    else:
        logging.error(f"Validation failed: {input_file}")
        sys.exit(1)


def tag_command(args: argparse.Namespace) -> None:
    """
    Subcommand handler for 'tag': enriches a definition CSV with canonical SunPM tags.

    Args:
        args: Parsed command line arguments.
    """
    input_file = getattr(args, "input_file", None)
    if not input_file or not os.path.exists(input_file):
        logging.error(f"File not found: {input_file}")
        sys.exit(1)

    output = getattr(args, "output", None) or input_file
    equipment_type = getattr(args, "category", "")
    overwrite = getattr(args, "overwrite", False)
    normalize_legacy = not getattr(args, "no_normalize", False)

    from DefFileGenerator.knowledge_miner import enrich_definition_file

    count = enrich_definition_file(
        input_path=input_file,
        output_path=output,
        equipment_type=equipment_type,
        overwrite_existing=overwrite,
        normalize_legacy=normalize_legacy,
    )
    logging.info(
        f"SunPM Tag enrichment complete for {input_file}. Updated {count} tag(s). Saved to {output}"
    )


def audit_command(args: argparse.Namespace) -> None:
    """
    Subcommand handler for 'audit': verifies syntax, address collisions, tags, and units.
    Optionally applies automated non-destructive fixes.

    Args:
        args: Parsed command line arguments.
    """
    from dataclasses import asdict

    from DefFileGenerator.knowledge_miner import (
        audit_definition_file,
        audit_definitions_directory,
        auto_fix_definition_file,
    )

    target = getattr(args, "target", "production")
    strict = getattr(args, "strict", False)
    strict_overlap = getattr(args, "strict_overlap", False)
    do_fix = getattr(args, "fix", False)
    as_json = getattr(args, "json", False)
    output = getattr(args, "output", None)

    if not os.path.exists(target):
        logging.error(f"Target path not found: {target}")
        sys.exit(1)

    if os.path.isfile(target):
        fix_stats = None
        if do_fix:
            fix_target = output or target
            fix_stats = auto_fix_definition_file(target, output_path=fix_target)
            logging.info(
                f"Auto-fix applied to {target}: "
                f"{fix_stats['tags_normalized']} normalized, "
                f"{fix_stats['tags_inferred']} inferred, "
                f"{fix_stats['duplicates_removed']} duplicates removed."
            )
            report_target = fix_target
        else:
            report_target = target

        report = audit_definition_file(report_target, strict_overlap=strict_overlap)

        if as_json:
            out_data: dict[str, Any] = asdict(report)
            if fix_stats:
                out_data["fix_applied"] = fix_stats
            print(json.dumps(out_data, indent=2))
        else:
            logging.info(f"Audited {report.filepath} ({report.register_count} registers)")
            if report.errors:
                logging.error(f"Found {len(report.errors)} ERROR(s):")
                for err in report.errors:
                    logging.error(f"  Line {err.line} [{err.code}]: {err.message}")
            if report.warnings:
                logging.warning(f"Found {len(report.warnings)} WARNING(s):")
                for warn in report.warnings:
                    logging.warning(f"  Line {warn.line} [{warn.code}]: {warn.message}")
            if report.infos and getattr(args, "verbose", False):
                logging.info(f"Found {len(report.infos)} INFO note(s):")
                for inf in report.infos:
                    logging.info(f"  Line {inf.line} [{inf.code}]: {inf.message}")

        has_failed = bool(report.errors) or (strict and bool(report.warnings))
        if has_failed:
            sys.exit(1)

    elif os.path.isdir(target):
        fix_summary = {"tags_normalized": 0, "tags_inferred": 0, "duplicates_removed": 0}
        if do_fix:
            for p in iter_definition_csvs(Path(target)):
                s = auto_fix_definition_file(p)
                for k, v in s.items():
                    fix_summary[k] += v
            logging.info(
                f"Batch auto-fix applied to {target}: "
                f"{fix_summary['tags_normalized']} normalized, "
                f"{fix_summary['tags_inferred']} inferred, "
                f"{fix_summary['duplicates_removed']} duplicates removed."
            )

        reports = audit_definitions_directory(target, strict_overlap=strict_overlap)
        total_files = len(reports)
        total_regs = sum(r.register_count for r in reports.values())
        total_errors = sum(len(r.errors) for r in reports.values())
        total_warnings = sum(len(r.warnings) for r in reports.values())
        total_infos = sum(len(r.infos) for r in reports.values())
        invalid_files = [f for f, r in reports.items() if not r.is_valid]

        if as_json:
            payload: dict[str, Any] = {
                "summary": {
                    "total_files": total_files,
                    "valid_files": total_files - len(invalid_files),
                    "invalid_files": len(invalid_files),
                    "total_registers": total_regs,
                    "total_errors": total_errors,
                    "total_warnings": total_warnings,
                    "total_infos": total_infos,
                },
                "reports": {f: asdict(r) for f, r in reports.items()},
            }
            if do_fix:
                payload["fix_applied"] = fix_summary
            print(json.dumps(payload, indent=2))
        else:
            logging.info(
                f"Audited {total_files} definition files ({total_regs:,} registers) in '{target}'."
            )
            logging.info(
                f"Results: {total_files - len(invalid_files)}/{total_files} valid, "
                f"{total_errors} error(s), {total_warnings} warning(s), {total_infos} info(s)."
            )
            if invalid_files:
                logging.error(f"Files with errors ({len(invalid_files)}):")
                for f in invalid_files:
                    logging.error(f"  - {f}: {len(reports[f].errors)} error(s)")
            if strict and total_warnings > 0:
                logging.error(f"--strict enabled and {total_warnings} warning(s) found.")

        has_failed = total_errors > 0 or (strict and total_warnings > 0)
        if has_failed:
            sys.exit(1)

    else:
        logging.error(f"Target path not found or not a file/directory: {target}")
        sys.exit(1)


def train_command(args: argparse.Namespace) -> None:
    """
    Subcommand handler for 'train': learns empirical metrics, data types, units,
    action codes, and official SunPM tags from definition CSVs, Excel workbooks,
    INI profiles, and XML tables.

    Args:
        args: Parsed command line arguments.
    """
    from DefFileGenerator.knowledge_miner import train_knowledge_from_definitions

    definitions_dir = getattr(args, "dir", "production")
    export_json = getattr(args, "export_json", None)
    summary = getattr(args, "summary", False)
    include_all = getattr(args, "include_all", False)
    include_excel = include_all or getattr(args, "include_excel", False)
    include_ini = include_all or getattr(args, "include_ini", False)
    include_xml = include_all or getattr(args, "include_xml", False)

    if not os.path.exists(definitions_dir):
        logging.error(f"Definitions directory not found: {definitions_dir}")
        sys.exit(1)

    if export_json and os.path.exists(export_json):
        patterns = ["*.csv"]
        if include_excel:
            patterns.extend(["*.xls", "*.xlsx"])
        if include_ini:
            patterns.append("*.ini")
        if include_xml:
            patterns.append("*.xml")
        sources = (
            path
            for pattern in patterns
            for path in iter_definition_csvs(Path(definitions_dir), pattern)
        )
        OutputPaths(sources).reserve(export_json)

    knowledge = train_knowledge_from_definitions(
        directories=definitions_dir,
        force_retrain=True,
        include_excel=include_excel,
        include_ini=include_ini,
        include_xml=include_xml,
    )

    logging.info(
        f"Knowledge training successful: "
        f"{knowledge.total_definitions_mined} files, "
        f"{knowledge.total_registers_mined:,} registers mined, "
        f"{len(knowledge.name_to_tag):,} distinct variable-to-tag mappings learned."
    )

    if summary:
        top_tags = sorted(knowledge.tag_counts.items(), key=lambda x: x[1], reverse=True)[:15]
        logging.info("Top SunPM Tags in dataset:")
        for tag, count in top_tags:
            logging.info(f"  {tag:<15}: {count} occurrences")

    if export_json:
        data = knowledge.to_dict()
        with staged_text_output(export_json) as f:
            json.dump(data, f, indent=2)
        logging.info(f"Exported learned dataset knowledge to {export_json}")
