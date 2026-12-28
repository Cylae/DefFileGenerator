#!/usr/bin/env python3
"""Discovery, reporting, versioning, and catalog management CLI commands."""

from __future__ import annotations

import argparse
import json
import logging
import os
import re
import sys
from pathlib import Path

from DefFileGenerator.io_utils import (
    OutputPaths,
    iter_definition_csvs,
    staged_text_output,
)

from .commands_convert import _plan_sunspec
from .metadata import _guard_source_output


def discover_command(args: argparse.Namespace) -> None:
    """
    Subcommand handler for 'discover': autonomously discovers manufacturer Modbus docs,
    extracts registers, normalizes semantics, validates against 5 Pillars, and exports target CSV.

    Args:
        args: Parsed command line arguments.
    """
    import asyncio

    from DefFileGenerator.discovery.cache import DiscoveryCache
    from DefFileGenerator.discovery.document_fetcher import MAX_DOWNLOAD_BYTES
    from DefFileGenerator.discovery.models import ExportTarget
    from DefFileGenerator.discovery.orchestrator import WorkflowOrchestrator

    allow_online = bool(getattr(args, "allow_online", False))
    cache_dir_arg = getattr(args, "cache_dir", None)
    cache = DiscoveryCache(cache_dir_arg) if cache_dir_arg else None
    orchestrator = WorkflowOrchestrator(allow_online=allow_online, cache=cache)
    target_enum = (
        ExportTarget.WEBDYN_SUNPM
        if getattr(args, "target", "webdyn_sunpm") != "webdyn_classic"
        else ExportTarget.WEBDYN_CLASSIC
    )

    override_bytes: bytes | None = None
    override_filename = "manual.pdf"
    doc_arg = getattr(args, "document", None)
    if doc_arg:
        doc_path = Path(doc_arg)
        if not doc_path.is_file():
            logging.error(f"Specified fallback document does not exist: {doc_arg}")
            sys.exit(1)
        with doc_path.open("rb") as document:
            override_bytes = document.read(MAX_DOWNLOAD_BYTES + 1)
        if not override_bytes or len(override_bytes) > MAX_DOWNLOAD_BYTES:
            logging.error("Manual document must contain 1 to %d bytes.", MAX_DOWNLOAD_BYTES)
            sys.exit(1)
        override_filename = doc_path.name

    logging.info(f"Starting autonomous Modbus discovery for query: '{args.query}'")
    result = asyncio.run(
        orchestrator.run(
            query=args.query,
            target=target_enum,
            enable_ocr=getattr(args, "ocr", True),
            override_file_bytes=override_bytes,
            override_filename=override_filename,
        )
    )

    if not result.success:
        logging.error(
            f"Autonomous discovery failed [{result.status.value}]: {result.error_message}"
        )
        sys.exit(1)

    # Determine output path
    output_path = getattr(args, "output", None)
    if not output_path:
        mfg = result.identity.manufacturer if result.identity else "Generic"
        mdl = result.identity.exact_model if result.identity else "Equipment"
        cat = result.model.category if result.model else "Inverter"
        prefix_map = {
            "Meter": "MET",
            "Battery": "BAT",
            "Logger": "COM",
            "Sensor": "SEN",
            "Other": "OTH",
            "IO": "OTH",
        }
        prefix = prefix_map.get(cat, "INV")
        clean_mfg = re.sub(r"[^a-zA-Z0-9_-]", "_", mfg)
        clean_mdl = re.sub(r"[^a-zA-Z0-9_-]", "_", mdl)
        output_path = f"{prefix}_{clean_mfg}_{clean_mdl}.csv"

    _guard_source_output(output_path, getattr(args, "report", None))
    _guard_source_output(doc_arg, getattr(args, "report", None))
    if doc_arg:
        _guard_source_output(doc_arg, output_path)
    if os.path.exists(output_path) and not getattr(args, "force", False):
        logging.error(f"Output file already exists: '{output_path}'. Use --force to overwrite.")
        sys.exit(1)

    publish_sunspec = _plan_sunspec(
        doc_arg,
        output_path,
        mode=getattr(args, "sunspec", "auto"),
        manufacturer=result.identity.manufacturer if result.identity else None,
        model=result.identity.exact_model if result.identity else None,
        category=result.model.category if result.model else None,
        base=getattr(args, "sunspec_base", None),
        ports=getattr(args, "sunspec_ports", None),
        force=getattr(args, "force", False),
        raw_text=result.evidence_report,
        protected=(getattr(args, "report", None),),
    )
    out_parent = os.path.dirname(os.path.abspath(output_path))
    if out_parent:
        os.makedirs(out_parent, exist_ok=True)
    with staged_text_output(output_path, encoding="utf-8") as f:
        f.write(result.csv_content or "")

    reg_count = len(result.model.registers) if result.model else 0
    logging.info(
        f"Definition generated and checked offline [{reg_count} registers] -> {output_path}"
    )

    report_path = getattr(args, "report", None)
    if report_path and result.evidence_report:
        rep_parent = os.path.dirname(os.path.abspath(report_path))
        if rep_parent:
            os.makedirs(rep_parent, exist_ok=True)
        with staged_text_output(report_path, encoding="utf-8") as f:
            f.write(result.evidence_report)
        logging.info(f"Cryptographic evidence ledger saved to: {report_path}")

    if publish_sunspec:
        publish_sunspec()


def report_command(args: argparse.Namespace) -> None:
    """
    Subcommand handler for 'report': generates comprehensive technical reports in Markdown/JSON.

    Args:
        args: Parsed command line arguments.
    """
    from DefFileGenerator.report_generator import (
        analyze_definitions_directory,
        export_report_json,
        generate_directory_technical_report,
        generate_single_definition_report,
    )

    target = getattr(args, "target", "production")
    output = getattr(args, "output", None)
    json_path = getattr(args, "json", None)

    if not os.path.exists(target):
        logging.error(f"Target path not found: {target}")
        sys.exit(1)

    if os.path.isfile(target):
        out_report = output or f"{os.path.splitext(target)[0]}_report.md"
        _guard_source_output(target, out_report)
        _guard_source_output(target, json_path)
        _guard_source_output(out_report, json_path)
        generate_single_definition_report(target, output_report_path=out_report)
        logging.info(f"Technical report generated: {out_report}")
        if json_path:
            from DefFileGenerator.report_generator import analyze_definition_file

            file_stats = analyze_definition_file(target)
            export_report_json(file_stats, json_path)
            logging.info(f"Structured metrics exported: {json_path}")
    elif os.path.isdir(target):
        out_report = output or os.path.join(target, "RAPPORT_TECHNIQUE_GENERATION.md")
        paths = OutputPaths(iter_definition_csvs(Path(target)))
        paths.reserve(out_report)
        paths.reserve(json_path)
        generate_directory_technical_report(target, output_report_path=out_report)
        logging.info(f"Directory technical report generated: {out_report}")
        if json_path:
            dir_stats = analyze_definitions_directory(target)
            export_report_json(dir_stats, json_path)
            logging.info(f"Structured metrics exported: {json_path}")


def commit_command(args: argparse.Namespace) -> None:
    """Subcommand handler for 'commit': creates a version snapshot of definition files."""
    import datetime

    from DefFileGenerator.version_manager import DefinitionVersionControl

    path = getattr(args, "path", "production")
    msg = getattr(args, "message", None) or getattr(args, "pos_message", None)
    if not msg:
        now_str = datetime.datetime.now(datetime.UTC).strftime("%Y-%m-%d %H:%M:%S UTC")
        msg = f"Snapshot of {path} definitions ({now_str})"
    author = (
        getattr(args, "author", None)
        or os.environ.get("USERNAME")
        or os.environ.get("USER")
        or "System"
    )
    tag_arg = getattr(args, "tag", None)
    tags = [t.strip() for t in tag_arg.split(",") if t.strip()] if tag_arg else None

    vc = DefinitionVersionControl(store_dir=getattr(args, "store_dir", None))
    commit_res = vc.commit(source_dir=path, message=msg, author=author, tags=tags)
    print(f"[OK] Commit {commit_res.commit_id} created successfully.")
    print(f"     Author   : {commit_res.author}")
    print(f"     Timestamp: {commit_res.timestamp}")
    print(f"     Message  : {commit_res.message}")
    print(
        f"     Files    : {commit_res.files_count} files | {commit_res.total_registers} registers"
    )
    print(
        f"     Changes  : +{commit_res.changes_summary.get('added', 0)} added, "
        f"~{commit_res.changes_summary.get('modified', 0)} modified, "
        f"-{commit_res.changes_summary.get('deleted', 0)} deleted"
    )


def history_command(args: argparse.Namespace) -> None:
    """Subcommand handler for 'history' (or 'log'): lists version commits."""
    import json

    from DefFileGenerator.version_manager import DefinitionVersionControl

    vc = DefinitionVersionControl(store_dir=getattr(args, "store_dir", None))
    limit = getattr(args, "limit", 20)
    file_name = getattr(args, "file", None)
    commits = vc.log(limit=limit, file_name=file_name)

    if getattr(args, "json", False):
        print(json.dumps(commits, indent=2, ensure_ascii=False))
        return

    if not commits:
        print("No definition commits found in history repository.")
        return

    print("=" * 80)
    target_str = f" for {file_name}" if file_name else ""
    print(f"DEFINITION VERSION HISTORY{target_str}")
    print("=" * 80)
    for c in commits:
        print(f"Commit: {c['commit_id']} | {c['timestamp'][:19]} | {c['author']}")
        print(f"        {c['message']}")
        changes = c.get("changes", {})
        print(
            f"        Files: {c['files_count']} "
            f"(+{changes.get('added', 0)} ~{changes.get('modified', 0)} -{changes.get('deleted', 0)})"
        )
        print("-" * 80)


def diff_command(args: argparse.Namespace) -> None:
    """Subcommand handler for 'diff': computes semantic differences between definition commits."""
    import json

    from DefFileGenerator.version_manager import DefinitionVersionControl

    vc = DefinitionVersionControl(store_dir=getattr(args, "store_dir", None))
    cid_a = getattr(args, "commit_a", None) or vc.get_head()
    if not cid_a:
        print("No definition commits found in history repository to diff.")
        return

    cid_b = getattr(args, "commit_b", None)
    file_name = getattr(args, "file", None)

    diff_data = vc.diff(commit_id_a=cid_a, commit_id_b=cid_b, file_name=file_name)

    if getattr(args, "json", False):
        print(json.dumps(diff_data, indent=2, ensure_ascii=False))
        return

    print("=" * 80)
    cmp_str = diff_data["commit_b"] or "Parent"
    print(f"DEFINITION DIFF: {diff_data['commit_a']} vs {cmp_str}")
    print("=" * 80)
    print(f"Files Added   : {len(diff_data['added_files'])}: {diff_data['added_files'][:10]}")
    print(f"Files Removed : {len(diff_data['removed_files'])}: {diff_data['removed_files'][:10]}")
    print(f"Files Modified: {len(diff_data['modified_files'])}: {diff_data['modified_files'][:10]}")

    for fname, fdiff in diff_data.get("file_diffs", {}).items():
        print(f"\n--- {fname} ---")
        if fdiff.get("header_changed"):
            print(f"  Header: {fdiff.get('old_header')} -> {fdiff.get('new_header')}")
        print(f"  Added registers   : {fdiff.get('added_registers_count')}")
        print(f"  Removed registers : {fdiff.get('removed_registers_count')}")
        print(f"  Modified registers: {fdiff.get('modified_registers_count')}")
        for mod in fdiff.get("modified_registers", [])[:5]:
            print(f"    Register {mod['address']} ({mod['name']}): {mod['changes']}")


def restore_command(args: argparse.Namespace) -> None:
    """Subcommand handler for 'restore': restores files from a past commit."""
    from DefFileGenerator.version_manager import DefinitionVersionControl

    vc = DefinitionVersionControl(store_dir=getattr(args, "store_dir", None))
    cid = getattr(args, "commit_id", None) or vc.get_head()
    if not cid:
        logging.error("No definition commits found in history repository to restore from.")
        sys.exit(1)

    dest = getattr(args, "dest", "production")
    fname = getattr(args, "file", None)
    dry_run = getattr(args, "dry_run", False)

    restored = vc.restore(commit_id=cid, target_dir=dest, file_name=fname, dry_run=dry_run)
    dry_prefix = "(Dry-run) " if dry_run else ""
    print(f"[OK] {dry_prefix}Restored {len(restored)} files from commit {cid} to {dest}.")
    for r in restored[:10]:
        print(f"     -> {r.name}")
    if len(restored) > 10:
        print(f"     ... (+{len(restored) - 10} files)")


def duplicates_command(args: argparse.Namespace) -> None:
    """Subcommand handler for 'duplicates': analyzes and reports duplicate definitions."""
    import json

    from DefFileGenerator.duplicate_detector import DuplicateDetector

    path = getattr(args, "path", "production")
    target_path = Path(path)
    if not target_path.is_dir():
        logging.error(f"Target directory not found: {target_path}")
        sys.exit(1)
    report_out = getattr(args, "report_out", None)
    if report_out and os.path.exists(report_out):
        OutputPaths(iter_definition_csvs(target_path)).reserve(report_out)
    detector = DuplicateDetector(path)
    report = detector.scan()

    if report_out:
        md_content = detector.format_markdown_report(report)
        rep_parent = os.path.dirname(os.path.abspath(report_out))
        if rep_parent:
            os.makedirs(rep_parent, exist_ok=True)
        with staged_text_output(str(report_out), encoding="utf-8") as fp:
            fp.write(md_content)
        if not getattr(args, "json", False):
            print(f"[OK] Duplicate audit report written to: {report_out}")

    if getattr(args, "json", False):
        print(json.dumps(report.to_dict(), indent=2, ensure_ascii=False))
        return

    print("=" * 80)
    print(f"DUPLICATE DEFINITION AUDIT: {report.target_directory}")
    print("=" * 80)
    print(f"Total Files Scanned         : {report.total_files_scanned}")
    print(f"Total Duplicate Files Found : {report.total_duplicate_files}")
    print(f"Exact SHA-256 Clusters      : {len(report.exact_hash_clusters)}")
    print(f"Category Conflict Clusters  : {len(report.category_conflict_clusters)}")
    print(f"Alias Synonym Clusters      : {len(report.alias_clusters)}")
    print(f"Hardware Family Clusters    : {len(report.exact_body_clusters)}")
    print("=" * 80)
    if report.exact_hash_clusters:
        print("\nExact SHA-256 Duplicates:")
        for c in report.exact_hash_clusters[:5]:
            print(f"  Canonical: {c.canonical_file} | Duplicates: {c.duplicate_files}")
    if report.category_conflict_clusters:
        print("\nCategory Conflicts (OTH_ vs Typed):")
        for c in report.category_conflict_clusters[:5]:
            print(f"  Canonical: {c.canonical_file} | Redundant: {c.duplicate_files}")
    if report.alias_clusters:
        print("\nAlias Synonyms:")
        for c in report.alias_clusters[:5]:
            print(f"  Canonical: {c.canonical_file} | Aliases: {c.duplicate_files}")


def consolidate_command(args: argparse.Namespace) -> None:
    """Subcommand handler for 'consolidate': merges per-range duplicates into Generic pairs."""
    import json

    from DefFileGenerator.range_consolidator import consolidate_directory

    target = Path(getattr(args, "path", "production"))
    if not target.is_dir():
        logging.error(f"Target directory not found: {target}")
        sys.exit(1)

    stats = consolidate_directory(
        target,
        generate_ini=not getattr(args, "no_ini", False),
        dedup_cross_range=not getattr(args, "no_cross_dedup", False),
    )
    if getattr(args, "json", False):
        print(json.dumps(stats, indent=2))
        return
    print(f"[OK] Consolidated {target}: {stats}")


def catalog_command(args: argparse.Namespace) -> None:
    """Subcommand handler for 'catalog': search, verify, or regenerate Classic INI companions."""
    from DefFileGenerator.catalog_service import (
        regenerate_catalog_inis,
        search_catalog,
        verify_catalog,
        verify_sources_manifest,
    )

    action = getattr(args, "catalog_action", None)
    target = Path(getattr(args, "path", "production"))
    as_json = bool(getattr(args, "json", False))

    if action == "check-sources":
        sources_arg = getattr(args, "sources", None) or "sources"
        sources_dir = Path(sources_arg)
        catalog_arg = getattr(args, "path", None)
        catalog_dir = Path(catalog_arg) if catalog_arg else None
        src_res = verify_sources_manifest(sources_dir, catalog_dir=catalog_dir)
        if as_json:
            print(json.dumps(src_res.to_dict(), indent=2, ensure_ascii=False))
        else:
            status_tag = "PASS" if src_res.passed else "FAIL"
            print(
                f"[{status_tag}] Sources manifest: {src_res.verified_documents}/"
                f"{src_res.manifest_documents} verified | missing={len(src_res.missing_files)} | "
                f"drift={len(src_res.hash_mismatches)} | unindexed={len(src_res.unindexed_files)} | "
                f"missing_defs={len(src_res.missing_definitions)}"
            )
            for item in (
                src_res.missing_files + src_res.hash_mismatches + src_res.missing_definitions
            )[:25]:
                print(f"  - {item}")
        if not src_res.passed:
            sys.exit(1)
        return

    if not target.is_dir():
        logging.error(f"Catalog directory not found: {target}")
        sys.exit(1)

    if action == "search":
        sources_arg = getattr(args, "sources_dir", None)
        try:
            search_res = search_catalog(
                target,
                sources_dir=Path(sources_arg) if sources_arg else None,
                query=getattr(args, "query", "") or "",
                manufacturer=getattr(args, "manufacturer", "") or "",
                prefix=getattr(args, "prefix", "") or "",
                min_registers=int(getattr(args, "min_registers", 0) or 0),
                limit=getattr(args, "limit", None),
            )
        except ValueError as exc:
            logging.error(str(exc))
            sys.exit(2)
        if as_json:
            print(json.dumps(search_res.to_dict(), indent=2, ensure_ascii=False))
            return
        print(
            f"[CATALOG] {search_res.matched_count}/{search_res.total_definitions} definitions "
            f"across {search_res.manufacturers_count} manufacturers ({search_res.catalog_dir})"
        )
        from DefFileGenerator.catalog_service import deployment_warning

        for entry in search_res.entries:
            ini_flag = "INI" if entry.has_ini else "NO-INI"
            src_flag = f"sources={len(entry.source_documents)}"
            if warning := deployment_warning(entry.filename):
                print(f"  [WARNING] {warning}")
            print(
                f"  [{entry.prefix}] {entry.manufacturer} / {entry.model} "
                f"({entry.registers} regs, {ini_flag}, {src_flag}) -> {entry.relative_path}"
            )
        return

    if action == "verify":
        verify_res = verify_catalog(
            target,
            strict_crlf=not bool(getattr(args, "no_strict_crlf", False)),
            check_ini_parity=not bool(getattr(args, "no_ini_parity", False)),
        )
        if as_json:
            print(json.dumps(verify_res.to_dict(), indent=2, ensure_ascii=False))
        else:
            status_tag = "PASS" if verify_res.passed else "FAIL"
            print(
                f"[{status_tag}] Catalog verify: {verify_res.valid_csvs}/{verify_res.total_csvs} "
                f"valid CSVs | missing_ini={verify_res.missing_inis} | "
                f"stale_ini={verify_res.stale_inis} | invalid_ini={verify_res.invalid_inis}"
            )
            for issue in verify_res.issues[:25]:
                combined = list(issue.pillar_issues) + list(issue.ini_issues)
                print(f"  - {issue.relative_path}: {'; '.join(combined[:3])}")
        if not verify_res.passed:
            sys.exit(1)
        return

    if action == "regenerate-ini":
        check_only = bool(getattr(args, "check", False))
        regen_res = regenerate_catalog_inis(target, check_only=check_only)
        if as_json:
            print(json.dumps(regen_res.to_dict(), indent=2, ensure_ascii=False))
        else:
            mode_label = "CHECK" if check_only else "REGEN"
            print(
                f"[{mode_label}] Companion INIs: total={regen_res.total_csvs} | "
                f"up_to_date={regen_res.up_to_date} | updated={regen_res.updated} | "
                f"stale={regen_res.stale} | errors={regen_res.errors}"
            )
            for rel in regen_res.changed_files[:25]:
                print(f"  * {rel}")
            for err in regen_res.error_files[:25]:
                print(f"  ! {err}")
        if regen_res.errors > 0 or (check_only and regen_res.stale > 0):
            sys.exit(1)
        return

    if action == "check-sources":
        sources_arg = getattr(args, "sources", None) or "sources"
        sources_dir = Path(sources_arg)
        catalog_arg = getattr(args, "path", None)
        catalog_dir = Path(catalog_arg) if catalog_arg else None
        src_res = verify_sources_manifest(sources_dir, catalog_dir=catalog_dir)
        if as_json:
            print(json.dumps(src_res.to_dict(), indent=2, ensure_ascii=False))
        else:
            status_tag = "PASS" if src_res.passed else "FAIL"
            print(
                f"[{status_tag}] Sources manifest: {src_res.verified_documents}/"
                f"{src_res.manifest_documents} verified | missing={len(src_res.missing_files)} | "
                f"drift={len(src_res.hash_mismatches)} | unindexed={len(src_res.unindexed_files)} | "
                f"missing_defs={len(src_res.missing_definitions)}"
            )
            for item in (
                list(src_res.missing_files[:10])
                + list(src_res.hash_mismatches[:10])
                + list(src_res.unindexed_files[:10])
                + list(src_res.missing_definitions[:10])
            ):
                print(f"  ! {item}")
        if not src_res.passed:
            sys.exit(1)
        return

    logging.error("Specify a catalog sub-action: search, verify, regenerate-ini, or check-sources.")
    sys.exit(2)
