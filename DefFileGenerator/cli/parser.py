#!/usr/bin/env python3
"""Argument parser and CLI entrypoint dispatcher."""

from __future__ import annotations

import argparse
import json
import logging
import os
import sys
from collections.abc import Callable

from DefFileGenerator._version import __version__
from DefFileGenerator.io_utils import staged_text_output, version_ledger_path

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
    batch_command,
    compile_command,
    extract_command,
    generate_command,
    run_command,
)
from .commands_lab import (
    probe_command,
    verify_live_command,
)
from .commands_quality import (
    audit_command,
    tag_command,
    train_command,
    validate_command,
)
from .metadata import _get_default_output, _guard_source_output, setup_logging


def _build_arg_parser() -> argparse.ArgumentParser:
    """Build and configure the top-level CLI ArgumentParser and all subparsers."""
    parser = argparse.ArgumentParser(
        prog="deffilegen",
        description="WebdynSunPM Definition Tool",
        epilog=(
            "Examples:\n"
            "  deffilegen run input.xlsx --manufacturer Huawei --model SUN2000 -o huawei.csv\n"
            "  deffilegen extract doc.pdf -o registers.csv\n"
            "  deffilegen generate registers.csv --manufacturer SMA --model STP5000 -o sma.csv\n"
            "  deffilegen validate definition.csv\n\n"
            "Exit codes:\n"
            "  0: Success\n"
            "  1: Execution error\n"
            "  2: Usage / argument error"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("--version", action="version", version=f"deffilegen {__version__}")
    parser.add_argument("--gui", action="store_true", help="Launch Windows 11 Desktop Application")
    parser.add_argument(
        "--web", action="store_true", help="Launch WebdynSunPM Studio Web Application (FastAPI)"
    )
    parser.add_argument("-v", "--verbose", action="store_true", help="Verbose logging")
    parser.add_argument("-q", "--quiet", action="store_true", help="Quiet logging")

    subparsers = parser.add_subparsers(dest="command", help="Sub-commands")

    def add_common_flags(p: argparse.ArgumentParser) -> None:
        p.add_argument(
            "-v",
            "--verbose",
            action="store_true",
            default=argparse.SUPPRESS,
            help="Verbose logging",
        )
        p.add_argument(
            "-q", "--quiet", action="store_true", default=argparse.SUPPRESS, help="Quiet logging"
        )

    def add_sunspec_flags(p: argparse.ArgumentParser) -> None:
        p.add_argument(
            "--sunspec",
            choices=["auto", "force", "off"],
            default="auto",
            help="Conditional SunSpec definition file generation mode (default: auto)",
        )
        p.add_argument(
            "--sunspec-base",
            type=int,
            choices=range(65536),
            metavar="0..65535",
            default=None,
            help="Modbus base address for SunSpec models (default: auto-detected, 40000)",
        )
        p.add_argument(
            "--sunspec-ports",
            type=int,
            choices=range(65),
            metavar="0..64",
            default=None,
            help="Explicit number of MPPT strings or DC ports for repeating models 160 / 714",
        )

    def add_protocol_intel_flags(p: argparse.ArgumentParser) -> None:
        p.add_argument(
            "--address-convention",
            choices=["none", "auto", "modicon5", "modicon6", "one_based"],
            default="none",
            help="Modbus address convention (default: none)",
        )
        p.add_argument(
            "--byte-order",
            choices=["ABCD", "CDAB", "BADC", "DCBA"],
            default=None,
            help="Explicit multi-word byte order (ABCD, CDAB, BADC, DCBA)",
        )
        p.add_argument(
            "--sort-registers",
            action="store_true",
            help="Sort output registers deterministically by FC and address",
        )
        p.add_argument(
            "--deduplicate",
            choices=["warn", "drop", "strict"],
            default="warn",
            help="Policy for duplicate/overlapping register addresses (default: warn)",
        )
        p.add_argument(
            "--canonicalize-units",
            action="store_true",
            help="Normalize engineering unit spellings (e.g. degrees Celsius and ohms)",
        )
        p.add_argument(
            "--extract-units-from-name",
            action="store_true",
            help="Extract embedded trailing units from register names when Unit is empty",
        )

    # GUI
    parser_gui = subparsers.add_parser("gui", help="Launch Windows 11 Desktop Application")
    add_common_flags(parser_gui)

    # Web Subparser
    parser_web = subparsers.add_parser(
        "web", help="Launch WebdynSunPM Studio Web Application (FastAPI)"
    )
    add_common_flags(parser_web)
    parser_web.add_argument(
        "--host",
        default="127.0.0.1",
        help="Host address to bind the server to (default: 127.0.0.1)",
    )
    parser_web.add_argument(
        "-p", "--port", type=int, default=8000, help="Port to listen on (default: 8000)"
    )
    parser_web.add_argument(
        "--open", action="store_true", help="Automatically open browser on server startup"
    )

    # Discover Subparser
    parser_discover = subparsers.add_parser(
        "discover",
        help="Look up a Modbus reference or use a local document to generate a definition",
    )
    add_common_flags(parser_discover)
    add_sunspec_flags(parser_discover)
    parser_discover.add_argument(
        "query",
        nargs="?",
        default="auto",
        help="Equipment reference query (optional when --document is provided; defaults to 'auto')",
    )
    parser_discover.add_argument("-o", "--output", help="Output definition CSV path")
    parser_discover.add_argument(
        "--document",
        help="Manual source document fallback (PDF/Excel/CSV) if offline",
    )
    parser_discover.add_argument(
        "--target",
        choices=["webdyn_sunpm"],
        default="webdyn_sunpm",
        help="Target output format (default: webdyn_sunpm)",
    )
    parser_discover.add_argument(
        "--ocr",
        action="store_true",
        default=True,
        help="Enable bounded OCR fallback for scanned PDFs",
    )
    parser_discover.add_argument(
        "--no-ocr",
        action="store_false",
        dest="ocr",
        help="Disable OCR fallback",
    )
    parser_discover.add_argument(
        "--report",
        help="Path to save cryptographic evidence ledger Markdown",
    )
    parser_discover.add_argument(
        "--allow-online",
        action="store_true",
        default=False,
        help="Allow online manufacturer manual search and retrieval (offline by default)",
    )
    parser_discover.add_argument(
        "--cache-dir",
        default=None,
        help="Override local discovery cache directory",
    )
    parser_discover.add_argument("--force", action="store_true", help="Force overwrite output file")

    # Validate
    parser_validate = subparsers.add_parser(
        "validate", help="Validate a WebdynSunPM definition file"
    )
    add_common_flags(parser_validate)
    parser_validate.add_argument("input_file", help="Definition CSV to validate")
    parser_validate.add_argument(
        "--lenient",
        action="store_true",
        help="Lenient validation (allow address overlaps)",
    )

    # Extract Subparser
    parser_extract = subparsers.add_parser("extract", help="Extract registers from documentation")
    add_common_flags(parser_extract)
    parser_extract.add_argument(
        "input_file", help="Source file (PDF/Excel/CSV/XML/JSON/MD/HTML/DOCX/YAML)"
    )
    parser_extract.add_argument("-o", "--output", help="Output CSV")
    parser_extract.add_argument("--mapping", help="Mapping JSON")
    parser_extract.add_argument("--sheet", help="Excel sheet")
    parser_extract.add_argument("--pages", help="PDF pages")
    parser_extract.add_argument(
        "--ocr",
        action="store_true",
        default=False,
        help="Enable optional OCR fallback for scanned raster PDFs",
    )
    parser_extract.add_argument("--address-offset", type=int, default=0, help="Address offset")
    parser_extract.add_argument(
        "--canonical-tags", action="store_true", help="Infer canonical SunPM tags during extraction"
    )
    parser_extract.add_argument("--force", action="store_true", help="Force overwrite output file")

    # Generate
    parser_generate = subparsers.add_parser("generate", help="Generate definition from CSV")
    add_common_flags(parser_generate)
    add_sunspec_flags(parser_generate)
    add_protocol_intel_flags(parser_generate)
    parser_generate.add_argument("input_file", nargs="?", help="Input CSV")
    parser_generate.add_argument("-o", "--output", help="Output definition CSV")
    parser_generate.add_argument("--manufacturer", help="Manufacturer name")
    parser_generate.add_argument("--model", help="Model name")
    parser_generate.add_argument("--template", action="store_true", help="Generate template")
    parser_generate.add_argument(
        "--template-mode", choices=["input", "definition"], default="input"
    )
    parser_generate.add_argument("--protocol", default="Modbus")
    parser_generate.add_argument("--category", default="Inverter")
    parser_generate.add_argument("--forced-write", default="")
    parser_generate.add_argument("--address-offset", type=int, default=0, help="Address offset")
    parser_generate.add_argument(
        "--encoding",
        default="utf-8",
        choices=["utf-8", "utf-16", "windows-1252", "ascii"],
        help="Output character encoding (default: utf-8 without BOM)",
    )
    parser_generate.add_argument("--report", help="Path to generate technical Markdown report")
    parser_generate.add_argument("--force", action="store_true", help="Force overwrite output file")

    # Run
    parser_run = subparsers.add_parser("run", help="Extract and Generate in one step")
    add_common_flags(parser_run)
    add_sunspec_flags(parser_run)
    add_protocol_intel_flags(parser_run)
    parser_run.add_argument(
        "input_file", nargs="?", help="Source file (PDF/Excel/CSV/XML/JSON/MD/HTML/DOCX/YAML)"
    )
    parser_run.add_argument("-o", "--output", help="Output definition CSV")
    parser_run.add_argument("--manufacturer", help="Manufacturer name")
    parser_run.add_argument("--model", help="Model name")
    parser_run.add_argument("--template", action="store_true", help="Generate template")
    parser_run.add_argument("--template-mode", choices=["input", "definition"], default="input")
    parser_run.add_argument("--mapping", help="Mapping JSON")
    parser_run.add_argument("--sheet", help="Excel sheet")
    parser_run.add_argument("--pages", help="PDF pages")
    parser_run.add_argument(
        "--ocr",
        action="store_true",
        default=False,
        help="Enable optional OCR fallback for scanned raster PDFs",
    )
    parser_run.add_argument("--protocol", default="Modbus")
    parser_run.add_argument("--category", default="Inverter")
    parser_run.add_argument("--forced-write", default="")
    parser_run.add_argument("--address-offset", type=int, default=0, help="Address offset")
    parser_run.add_argument(
        "--canonical-tags", action="store_true", help="Infer canonical SunPM tags during extraction"
    )
    parser_run.add_argument(
        "--encoding",
        default="utf-8",
        choices=["utf-8", "utf-16", "windows-1252", "ascii"],
        help="Output character encoding (default: utf-8 without BOM)",
    )
    parser_run.add_argument("--report", help="Path to generate technical Markdown report")
    parser_run.add_argument("--force", action="store_true", help="Force overwrite output file")
    parser_run.add_argument(
        "--no-validate", action="store_true", help="Skip post-generation validation"
    )
    parser_run.add_argument(
        "--target",
        "--export-format",
        dest="export_targets",
        action="append",
        default=None,
        help="Optional extra export target(s) via IR v3 BackendRegistry (repeatable or comma-separated)",
    )
    parser_run.add_argument(
        "--export-dir",
        help="Directory to write exported backend artifacts (defaults to output directory)",
    )

    # Compile (unified DefinitionCompiler)
    parser_compile = subparsers.add_parser(
        "compile",
        help="Compile documentation into validated SunPM CSV, optional Classic .ini, scorecard and loopback check",
    )
    add_common_flags(parser_compile)
    add_protocol_intel_flags(parser_compile)
    parser_compile.add_argument(
        "input_file", help="Source file (PDF/Excel/CSV/XML/JSON/MD/HTML/DOCX/YAML)"
    )
    parser_compile.add_argument("-o", "--output", help="Output WebdynSunPM CSV path")
    parser_compile.add_argument("--manufacturer", required=True, help="Manufacturer name")
    parser_compile.add_argument("--model", required=True, help="Model name")
    parser_compile.add_argument("--protocol", default="Modbus")
    parser_compile.add_argument("--category", default="Inverter")
    parser_compile.add_argument("--forced-write", default="")
    parser_compile.add_argument("--mapping", help="Mapping JSON")
    parser_compile.add_argument("--sheet", help="Excel sheet")
    parser_compile.add_argument("--pages", help="PDF pages")
    parser_compile.add_argument(
        "--ocr",
        action="store_true",
        default=False,
        help="Enable optional OCR fallback for scanned raster PDFs",
    )
    parser_compile.add_argument("--address-offset", type=int, default=0, help="Address offset")
    parser_compile.add_argument(
        "--encoding",
        default="utf-8",
        choices=["utf-8", "utf-16", "windows-1252", "ascii"],
        help="Output character encoding (default: utf-8 without BOM)",
    )
    parser_compile.add_argument(
        "--canonical-tags",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="Infer canonical SunPM tags during extraction (default: enabled)",
    )
    parser_compile.add_argument("--no-tag", action="store_true", help="Disable tag enrichment")
    parser_compile.add_argument(
        "--no-validate", action="store_true", help="Disable strict validation"
    )
    parser_compile.add_argument(
        "--emit-ini", help="Optional output path for WebdynSun Classic .ini"
    )
    parser_compile.add_argument(
        "--no-ini-optimize", action="store_true", help="Disable INI packing"
    )
    parser_compile.add_argument("--ini-max-gap", type=int, default=4, help="Max INI coalescing gap")
    parser_compile.add_argument(
        "--ini-max-read-regs", type=int, default=64, help="Max INI words per read request"
    )
    parser_compile.add_argument(
        "--no-split-64bit", action="store_true", help="Disable 64-bit register splitting in INI"
    )
    parser_compile.add_argument(
        "--verify-loopback", action="store_true", help="Run closed-loop VirtualModbusServer check"
    )
    parser_compile.add_argument("--scorecard-json", help="Save JSON compile summary & scorecard")
    parser_compile.add_argument(
        "--target",
        "--export-format",
        dest="export_targets",
        action="append",
        default=None,
        help=(
            "Target export backend(s), repeatable or comma-separated "
            "(webdyn_sunpm, webdyn_classic, sunspec_json, commissioning_bundle, "
            "mbpoll, home_assistant, telegraf, ir_json)"
        ),
    )
    parser_compile.add_argument(
        "--export-dir",
        help="Directory to write multi-target backend artifacts (defaults to output directory)",
    )
    parser_compile.add_argument(
        "--include-pdf",
        action="store_true",
        help="Attempt optional PDF rendering when commissioning_bundle target is selected",
    )
    parser_compile.add_argument("--force", action="store_true", help="Force overwrite output files")

    # Report
    parser_report = subparsers.add_parser(
        "report", help="Generate comprehensive technical reports for definitions"
    )
    add_common_flags(parser_report)
    parser_report.add_argument(
        "target",
        nargs="?",
        default="production",
        help="Definition file or directory to generate report for (default: production)",
    )
    parser_report.add_argument("-o", "--output", help="Output Markdown report path")
    parser_report.add_argument(
        "--json", "--export-json", dest="json", help="Optional JSON metrics export path"
    )

    # Tag
    parser_tag = subparsers.add_parser(
        "tag", help="Enrich definition CSV with official Webdyn SunPM tags"
    )
    add_common_flags(parser_tag)
    parser_tag.add_argument("input_file", help="Definition CSV file")
    parser_tag.add_argument("-o", "--output", help="Output definition CSV (defaults to in-place)")
    parser_tag.add_argument(
        "--category",
        default="",
        help="Equipment category (Inverter, Meter, Sensor, Battery, etc.)",
    )
    parser_tag.add_argument("--overwrite", action="store_true", help="Overwrite existing tags")
    parser_tag.add_argument(
        "--no-normalize",
        action="store_true",
        help="Do not normalize legacy tags to SunPM canonical standard",
    )

    # Audit
    parser_audit = subparsers.add_parser(
        "audit", help="Audit definition file(s) for errors, overlaps, tags, and units"
    )
    add_common_flags(parser_audit)
    parser_audit.add_argument(
        "target",
        nargs="?",
        default="production",
        help="Definition file or directory to audit (default: production)",
    )
    parser_audit.add_argument("--strict", action="store_true", help="Treat warnings as errors")
    parser_audit.add_argument(
        "--strict-overlap",
        action="store_true",
        help="Treat Modbus address overlaps as errors",
    )
    parser_audit.add_argument(
        "--fix",
        action="store_true",
        help="Automatically repair legacy tags, fill known tags, and remove duplicates",
    )
    parser_audit.add_argument(
        "-o", "--output", help="Output file when --fix is applied to a single file"
    )
    parser_audit.add_argument("--json", action="store_true", help="Output audit report as JSON")

    # Batch Subparser
    parser_batch = subparsers.add_parser(
        "batch", help="Batch convert a directory of documentation files into definition CSVs"
    )
    add_common_flags(parser_batch)
    add_sunspec_flags(parser_batch)
    parser_batch.add_argument(
        "input_dir", help="Directory or file containing documentation manuals"
    )
    parser_batch.add_argument(
        "-o",
        "--output-dir",
        default="generated_definitions",
        help="Output directory for generated CSVs",
    )
    parser_batch.add_argument("--manufacturer", help="Manufacturer override")
    parser_batch.add_argument(
        "--category", help="Category override (Inverter, Meter, Sensor, Battery)"
    )
    parser_batch.add_argument(
        "--protocol", default="Modbus", help="Modbus protocol (default: Modbus)"
    )
    parser_batch.add_argument(
        "--tag", action="store_true", help="Auto-enrich definitions with SunPM canonical tags"
    )
    parser_batch.add_argument(
        "--strict", action="store_true", help="Enforce strict validation on every file"
    )
    parser_batch.add_argument(
        "--force", action="store_true", help="Overwrite existing output files"
    )
    parser_batch.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="Recursively scan subdirectories for documentation files",
    )
    parser_batch.add_argument(
        "-j",
        "--jobs",
        type=int,
        default=1,
        help="Parallel batch workers, 1 to 32 (default: 1)",
    )
    parser_batch.add_argument("--report", help="Path to generate batch Markdown technical report")
    parser_batch.add_argument(
        "--consolidate",
        action="store_true",
        help="Organize into <Manufacturer>/<Range>/{WebdynSunPM,WebdynSun,sources} and merge into Generic files",
    )

    # Train
    parser_train = subparsers.add_parser(
        "train",
        help="Train semantic knowledge base from definition CSVs, Excel workbooks, INI profiles, and XML tables",
    )
    add_common_flags(parser_train)
    parser_train.add_argument(
        "--dir",
        default="production",
        help="Directory containing definition files (default: production)",
    )
    parser_train.add_argument("--export-json", help="Export learned knowledge to a JSON file")
    parser_train.add_argument(
        "--summary",
        action="store_true",
        help="Display summary of learned metrics and tag distribution",
    )
    parser_train.add_argument(
        "--include-all",
        action="store_true",
        help="Mine from all equipment formats (CSV, Excel, INI profiles, XML tables)",
    )
    parser_train.add_argument(
        "--include-excel",
        action="store_true",
        help="Mine also from Excel workbooks (.xlsx, .xls)",
    )
    parser_train.add_argument(
        "--include-ini",
        action="store_true",
        help="Mine also from INI equipment profile configurations (.ini)",
    )
    parser_train.add_argument(
        "--include-xml",
        action="store_true",
        help="Mine also from XML register table files (.xml)",
    )

    # Commit Subparser
    parser_commit = subparsers.add_parser(
        "commit", help="Create a version snapshot of definition files in history store"
    )
    add_common_flags(parser_commit)
    parser_commit.add_argument(
        "-m", "--message", default=None, help="Commit message describing the changes"
    )
    parser_commit.add_argument("pos_message", nargs="?", default=None, help=argparse.SUPPRESS)
    parser_commit.add_argument(
        "--path",
        default="production",
        help="Directory containing definitions to snapshot (default: production)",
    )
    parser_commit.add_argument("--author", help="Author of the commit")
    parser_commit.add_argument(
        "-t", "--tag", help="Comma-separated release tags to assign to this commit"
    )
    parser_commit.add_argument(
        "--store-dir", help="Custom version store directory (default: definitions_history)"
    )

    # History / Log Subparser
    parser_history = subparsers.add_parser(
        "history", aliases=["log"], help="Display version commit history log"
    )
    add_common_flags(parser_history)
    parser_history.add_argument(
        "-n", "--limit", type=int, default=20, help="Maximum number of commits to display"
    )
    parser_history.add_argument(
        "-f", "--file", help="Filter history for a specific definition filename"
    )
    parser_history.add_argument("--json", action="store_true", help="Output history log as JSON")
    parser_history.add_argument(
        "--store-dir", help="Custom version store directory (default: definitions_history)"
    )

    # Diff Subparser
    parser_diff = subparsers.add_parser(
        "diff", help="Show semantic Modbus differences between definition commits"
    )
    add_common_flags(parser_diff)
    parser_diff.add_argument(
        "commit_a", nargs="?", default=None, help="First commit ID (defaults to HEAD)"
    )
    parser_diff.add_argument(
        "commit_b", nargs="?", help="Second commit ID (defaults to parent of commit_a)"
    )
    parser_diff.add_argument("-f", "--file", help="Inspect diff for a single definition filename")
    parser_diff.add_argument("--json", action="store_true", help="Output diff as JSON")
    parser_diff.add_argument(
        "--store-dir", help="Custom version store directory (default: definitions_history)"
    )

    # Restore Subparser
    parser_restore = subparsers.add_parser("restore", help="Restore definitions from a past commit")
    add_common_flags(parser_restore)
    parser_restore.add_argument(
        "commit_id", nargs="?", default=None, help="Commit ID to restore from (defaults to HEAD)"
    )
    parser_restore.add_argument(
        "-d", "--dest", default="production", help="Destination directory (default: production)"
    )
    parser_restore.add_argument(
        "-f", "--file", help="Restore only a single specific definition file"
    )
    parser_restore.add_argument(
        "--dry-run", action="store_true", help="Simulate restore without writing files"
    )
    parser_restore.add_argument(
        "--store-dir", help="Custom version store directory (default: definitions_history)"
    )

    # Duplicates Subparser
    parser_duplicates = subparsers.add_parser(
        "duplicates",
        help="Audit and detect duplicate definition files and redundant classifications",
    )
    add_common_flags(parser_duplicates)
    parser_duplicates.add_argument(
        "--path", default="production", help="Directory to analyze (default: production)"
    )
    parser_duplicates.add_argument(
        "--report-out", help="Path to write detailed Markdown audit report"
    )
    parser_duplicates.add_argument(
        "--json", action="store_true", help="Output duplicates report as JSON"
    )

    # Consolidate Subparser
    parser_consolidate = subparsers.add_parser(
        "consolidate",
        help="Deduplicate and organize definitions into 1 Generic WebdynSunPM+WebdynSun pair per range",
    )
    add_common_flags(parser_consolidate)
    parser_consolidate.add_argument(
        "--path", default="production", help="Directory to consolidate (default: production)"
    )
    parser_consolidate.add_argument(
        "--no-ini", action="store_true", help="Skip WebdynSun Classic (.ini) conversion"
    )
    parser_consolidate.add_argument(
        "--no-cross-dedup", action="store_true", help="Keep identical cross-range duplicates"
    )
    parser_consolidate.add_argument(
        "--json", action="store_true", help="Output consolidation stats as JSON"
    )

    # Catalog Subparser (canonical search, 5-Pillar + INI verify, deterministic INI regeneration)
    parser_catalog = subparsers.add_parser(
        "catalog",
        help="Search, verify, and synchronize WebdynSunPM (.csv) & Classic (.ini) catalogs",
    )
    add_common_flags(parser_catalog)
    catalog_subparsers = parser_catalog.add_subparsers(dest="catalog_action", help="Catalog action")

    parser_cat_search = catalog_subparsers.add_parser(
        "search", help="Search and filter catalog definitions with source provenance"
    )
    add_common_flags(parser_cat_search)
    parser_cat_search.add_argument(
        "--path", default="production", help="Catalog directory to search (default: production)"
    )
    parser_cat_search.add_argument(
        "--sources-dir", help="Optional official sources directory (default: sibling sources/)"
    )
    parser_cat_search.add_argument("--query", default="", help="Free-text substring filter")
    parser_cat_search.add_argument("-m", "--manufacturer", default="", help="Manufacturer filter")
    parser_cat_search.add_argument(
        "-p", "--prefix", default="", help="Category prefix filter (INV, MET, SEN, BAT, COM, OTH)"
    )
    parser_cat_search.add_argument(
        "--min-registers", type=int, default=0, help="Minimum register row count"
    )
    parser_cat_search.add_argument("--limit", type=int, help="Maximum entries to return")
    parser_cat_search.add_argument("--json", action="store_true", help="Output result as JSON")

    parser_cat_verify = catalog_subparsers.add_parser(
        "verify", help="Audit all catalog CSVs (5 Pillars) and WebdynSun Classic INI parity"
    )
    add_common_flags(parser_cat_verify)
    parser_cat_verify.add_argument(
        "--path", default="production", help="Catalog directory to verify (default: production)"
    )
    parser_cat_verify.add_argument(
        "--no-strict-crlf", action="store_true", help="Disable strict CRLF line-ending check"
    )
    parser_cat_verify.add_argument(
        "--no-ini-parity", action="store_true", help="Skip companion .ini byte-parity audit"
    )
    parser_cat_verify.add_argument("--json", action="store_true", help="Output report as JSON")

    parser_cat_regen = catalog_subparsers.add_parser(
        "regenerate-ini",
        help="Deterministically regenerate (or dry-run check) companion WebdynSun Classic INIs",
    )
    add_common_flags(parser_cat_regen)
    parser_cat_regen.add_argument(
        "--path", default="production", help="Catalog directory (default: production)"
    )
    parser_cat_regen.add_argument(
        "--check", action="store_true", help="Dry-run audit; exit 1 if any INI is missing or stale"
    )
    parser_cat_regen.add_argument("--json", action="store_true", help="Output summary as JSON")

    parser_cat_sources = catalog_subparsers.add_parser(
        "check-sources",
        help="Verify sources/MANIFEST.json SHA-256 fixity, orphan files, and catalog links",
    )
    add_common_flags(parser_cat_sources)
    parser_cat_sources.add_argument(
        "--sources", default="sources", help="Official sources directory (default: sources)"
    )
    parser_cat_sources.add_argument(
        "--path",
        default="production",
        help="Catalog directory to cross-check (default: production)",
    )
    parser_cat_sources.add_argument("--json", action="store_true", help="Output summary as JSON")

    # Verify-Live Subparser (strictly read-only)
    parser_verify_live = subparsers.add_parser(
        "verify-live",
        help="Verify a definition CSV against a live Modbus device (strictly read-only)",
    )
    add_common_flags(parser_verify_live)
    parser_verify_live.add_argument("definition_file", help="WebdynSunPM definition CSV to verify")
    vl_target = parser_verify_live.add_mutually_exclusive_group(required=True)
    vl_target.add_argument("--host", help="Modbus TCP target host/IP")
    vl_target.add_argument("--rtu-port", help="Modbus RTU serial port (e.g. COM3, /dev/ttyUSB0)")
    parser_verify_live.add_argument(
        "--port", type=int, default=502, help="Modbus TCP port (default: 502)"
    )
    parser_verify_live.add_argument(
        "--unit-id", type=int, default=1, help="Modbus unit/slave ID (default: 1)"
    )
    parser_verify_live.add_argument(
        "--baudrate", type=int, default=9600, help="Modbus RTU baudrate (default: 9600)"
    )
    parser_verify_live.add_argument(
        "--timeout", type=float, default=2.0, help="Transport timeout in seconds (default: 2.0)"
    )
    parser_verify_live.add_argument(
        "--max-registers",
        type=int,
        default=250,
        help="Maximum register rows to read from target (default: 250)",
    )
    parser_verify_live.add_argument(
        "--fingerprint",
        action="store_true",
        help="Run address-convention and endianness fingerprinting diagnostics",
    )
    parser_verify_live.add_argument("--json", action="store_true", help="Output report as JSON")

    # Probe Subparser (strictly read-only)
    parser_probe = subparsers.add_parser(
        "probe",
        help="Probe live Modbus target for SunSpec models and protocol parameters (read-only)",
    )
    add_common_flags(parser_probe)
    probe_target = parser_probe.add_mutually_exclusive_group(required=True)
    probe_target.add_argument("--host", help="Modbus TCP target host/IP")
    probe_target.add_argument("--rtu-port", help="Modbus RTU serial port (e.g. COM3, /dev/ttyUSB0)")
    parser_probe.add_argument(
        "--port", type=int, default=502, help="Modbus TCP port (default: 502)"
    )
    parser_probe.add_argument(
        "--unit-id", type=int, default=1, help="Modbus unit/slave ID (default: 1)"
    )
    parser_probe.add_argument(
        "--sunspec",
        action="store_true",
        help="Scan for SunSpec 0x53756E53 header and enumerate active models",
    )
    parser_probe.add_argument(
        "--base",
        type=int,
        default=None,
        help="Explicit SunSpec/probe base address (default: scan 40000, 40001, 50000)",
    )
    parser_probe.add_argument(
        "--fingerprint",
        action="store_true",
        help="Fingerprint address convention (N vs N+1 vs N-1) and byte order",
    )
    parser_probe.add_argument(
        "--baudrate", type=int, default=9600, help="Modbus RTU baudrate (default: 9600)"
    )
    parser_probe.add_argument(
        "--timeout", type=float, default=2.0, help="Transport timeout in seconds (default: 2.0)"
    )
    parser_probe.add_argument("--json", action="store_true", help="Output report as JSON")

    for sub in (parser_extract, parser_run, parser_generate, parser_validate, parser_compile):
        sub.add_argument(
            "--diagnostics",
            metavar="PATH",
            help="Save structured JSON events, including failed conversions",
        )
    return parser


def _dispatch_diagnostic_command(
    args: argparse.Namespace,
    handler: Callable[[argparse.Namespace], None],
    input_file: str | None,
) -> None:
    """Guard source/output/ledger paths and run extract/validate/generate/run with optional diagnostics."""
    dest = getattr(args, "output", None)
    if (
        not dest
        and args.command in {"run", "compile"}
        and not getattr(args, "template", False)
        and args.manufacturer
        and args.model
    ):
        dest = _get_default_output(args.manufacturer, args.model)
    report = getattr(args, "report", None)
    diag_path = getattr(args, "diagnostics", None)
    if (
        dest
        and args.command in {"run", "generate", "compile"}
        and not getattr(args, "template", False)
    ):
        ledger = version_ledger_path(dest)
        if ledger:
            for path in (
                input_file,
                getattr(args, "mapping", None),
                dest,
                report,
                diag_path,
            ):
                _guard_source_output(path, str(ledger))
    for source in (input_file, getattr(args, "mapping", None)):
        for target in (dest, report, diag_path):
            _guard_source_output(source, target)
    _guard_source_output(dest, report)
    _guard_source_output(dest, diag_path)
    _guard_source_output(report, diag_path)
    for aux in (getattr(args, "emit_ini", None), getattr(args, "scorecard_json", None)):
        _guard_source_output(aux, diag_path)
    if not diag_path:
        handler(args)
        return
    if os.path.exists(diag_path) and not getattr(args, "force", False):
        raise ValueError("Diagnostics destination already exists")
    args.events = []
    success = False
    failure: BaseException | None = None
    exit_zero: SystemExit | None = None
    with staged_text_output(args.diagnostics) as stream:
        try:
            handler(args)
            success = True
        except SystemExit as exc:
            if exc.code in (0, None):
                success = True
                exit_zero = exc
            else:
                args.events.append(
                    dict(code="COMMAND_FAILED", message=str(exc), line=0, field="command")
                )
                failure = exc
        except Exception as exc:
            args.events.append(
                dict(code="COMMAND_FAILED", message=str(exc), line=0, field="command")
            )
            failure = exc
        json.dump(dict(success=success, events=args.events), stream, indent=2, allow_nan=False)
    if not success and failure is not None:
        raise failure
    if exit_zero is not None:
        raise exit_zero


def _run_cli(
    argv: list[str] | None = None,
    *,
    handlers: dict[str, Callable[[argparse.Namespace], None]] | None = None,
) -> None:
    """
    Parses CLI arguments and dispatches to the corresponding command handler.

    Args:
        argv: List of command line arguments (defaults to sys.argv[1:]).
    """
    _h = handlers or {}
    if argv is None:
        argv = sys.argv[1:]
    elif argv and (
        argv[0].endswith("main.py")
        or argv[0].endswith("doc_to_webdyn.py")
        or argv[0] == "main.py"
        or argv[0] == "doc_to_webdyn.py"
    ):
        argv = argv[1:]

    parser = _build_arg_parser()
    args = parser.parse_args(argv)

    if getattr(args, "gui", False) or args.command == "gui":
        from DefFileGenerator.gui import main as gui_main

        gui_main()
        sys.exit(0)

    if getattr(args, "web", False) or args.command == "web":
        from web.app import run_server

        run_server(
            host=getattr(args, "host", "127.0.0.1"),
            port=getattr(args, "port", 8000),
            open_browser=getattr(args, "open", False),
        )
        sys.exit(0)

    if not args.command:
        parser.print_help(sys.stderr)
        sys.exit(2)

    setup_logging(verbose=getattr(args, "verbose", False), quiet=getattr(args, "quiet", False))

    input_file = getattr(args, "input_file", None)
    if input_file:
        ext = os.path.splitext(input_file)[1].lower()
        if getattr(args, "pages", None) and ext != ".pdf":
            logging.warning("--pages is only applicable for PDF files. Ignoring.")
        if getattr(args, "sheet", None) and ext not in (".xlsx", ".xls", ".xlsm", ".xltx", ".xltm"):
            logging.warning("--sheet is only applicable for Excel files. Ignoring.")

    diagnostic_cmds: dict[str, tuple[str, Callable[[argparse.Namespace], None]]] = {
        "extract": ("extract_command", extract_command),
        "validate": ("validate_command", validate_command),
        "generate": ("generate_command", generate_command),
        "run": ("run_command", run_command),
        "compile": ("compile_command", compile_command),
    }
    if args.command in diagnostic_cmds:
        key, default_fn = diagnostic_cmds[args.command]
        _dispatch_diagnostic_command(args, _h.get(key, default_fn), input_file)
        return

    simple_cmds: dict[str, tuple[str, Callable[[argparse.Namespace], None]]] = {
        "discover": ("discover_command", discover_command),
        "report": ("report_command", report_command),
        "tag": ("tag_command", tag_command),
        "audit": ("audit_command", audit_command),
        "train": ("train_command", train_command),
        "batch": ("batch_command", batch_command),
        "commit": ("commit_command", commit_command),
        "history": ("history_command", history_command),
        "log": ("history_command", history_command),
        "diff": ("diff_command", diff_command),
        "restore": ("restore_command", restore_command),
        "duplicates": ("duplicates_command", duplicates_command),
        "consolidate": ("consolidate_command", consolidate_command),
        "catalog": ("catalog_command", catalog_command),
        "verify-live": ("verify_live_command", verify_live_command),
        "probe": ("probe_command", probe_command),
    }
    entry = simple_cmds.get(args.command)
    if entry is not None:
        key, default_fn = entry
        _h.get(key, default_fn)(args)


def main(
    args: list[str] | None = None,
    *,
    run_cli_fn: Callable[[list[str] | None], None] | None = None,
) -> None:
    """
    Main entrypoint invoked when executing `deffilegen` or `python -m DefFileGenerator.main`.

    Args:
        args: Optional list of argument strings.
    """
    try:
        (_run_cli if run_cli_fn is None else run_cli_fn)(args)
    except KeyboardInterrupt:
        sys.exit(130)
    except SystemExit:
        raise
    except Exception as e:
        logging.error(f"Unexpected error: {e}")
        sys.exit(1)
