#!/usr/bin/env python3
"""
Primary Command Line Interface for WebdynSunPM Definition Tool.

Provides unified sub-commands:
    - run: End-to-end extraction from documentation and Webdyn CSV generation.
    - extract: Parses input files into a clean intermediate tabular register CSV.
    - generate: Converts an intermediate register CSV into a validated Webdyn definition CSV.
    - validate: Audits an existing Webdyn definition file for compliance and syntax errors.
    - gui: Launches the native Windows 11 desktop application.
"""

from __future__ import annotations

import argparse
import concurrent.futures
import csv
import errno
import json
import logging
import os
import re
import shutil
import sys
import tempfile
import threading
from collections.abc import Callable, Iterator
from contextlib import nullcontext, suppress
from pathlib import Path
from typing import Any

# Ensure parent directory is in sys.path to support direct and packaged executions
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from DefFileGenerator._version import __version__
from DefFileGenerator.def_gen import (
    Generator,
    GeneratorConfig,
    peek_generator,
    run_generator,
)
from DefFileGenerator.extractor import Extractor, is_delimited_text
from DefFileGenerator.io_utils import (
    OutputPaths,
    _atomic_replace,
    iter_definition_csvs,
    paths_refer_to_same_file,
    staged_text_output,
    version_ledger_path,
)

ALLOWED_EXTENSIONS = frozenset(
    {".pdf", ".xlsx", ".xlsm", ".xltx", ".xltm", ".csv", ".tsv", ".txt", ".xml", ".json"}
)
_VERSION_LOCK = threading.Lock()
RE_SLUGIFY = re.compile(r"[^a-zA-Z0-9]")


def _guard_source_output(input_file: str | None, output: str | None) -> None:
    if input_file and output and paths_refer_to_same_file(input_file, output):
        logging.error("The output file must differ from the source file, even with --force.")
        sys.exit(1)


def setup_logging(verbose: bool = False, quiet: bool = False) -> None:
    """
    Configures console logging severity.

    Args:
        verbose: Enables DEBUG level logging.
        quiet: Suppresses INFO logging; only WARNING and ERROR are displayed.
    """
    level = logging.DEBUG if verbose else (logging.WARNING if quiet else logging.INFO)
    logging.basicConfig(level=level, format="%(levelname)s: %(message)s", force=True)


def _get_default_output(manufacturer: str, model: str) -> str:
    """
    Generates a standardized filename from manufacturer and model strings.

    Args:
        manufacturer: Manufacturer brand name (e.g. "Huawei").
        model: Equipment model identifier (e.g. "SUN2000").

    Returns:
        str: Output definition filename formatted as `<mfg>_<model>_definition.csv`.
    """
    m = RE_SLUGIFY.sub("_", manufacturer).lower()
    md = RE_SLUGIFY.sub("_", model).lower()
    return f"{m}_{md}_definition.csv"


KNOWN_MANUFACTURERS: tuple[str, ...] = (
    "Huawei",
    "SMA",
    "ABB",
    "SolarEdge",
    "GoodWe",
    "Growatt",
    "Sungrow",
    "Fronius",
    "Sofar",
    "SofarSolar",
    "Janitza",
    "Kaco",
    "Lettel",
    "Siebert",
    "Chint",
    "Atess",
    "Victron",
    "Socomec",
    "Legrand",
    "Acrel",
    "CarloGavazzi",
    "Carlo Gavazzi",
    "Hukseflux",
    "KippZonen",
    "Kipp & Zonen",
    "Delta",
    "Schneider",
    "FoxESS",
    "Fox ESS",
    "Dyness",
    "Mars",
    "MarsRenewable",
    "Mars Renewable",
    "Enphase",
    "Ingeteam",
    "Solax",
    "Deye",
    "ElMeasure",
    "Webdyn",
    "Answer Drives",
    "AnswerDrives",
    "X7",
    "X7 Energy",
    "X7 BESS",
)


def infer_metadata_from_filename(filepath: str | Path) -> tuple[str, str, str]:
    """
    Infers manufacturer, model, and equipment category from a document filepath.

    Args:
        filepath: Path to the documentation file.

    Returns:
        tuple[str, str, str]: (manufacturer, model, category)
    """
    path_obj = Path(filepath)
    stem = path_obj.stem
    full_str = f"{path_obj.parent.name} {stem}".lower()

    # 1. Infer Manufacturer (word-boundary match, longest first to avoid prefix collisions)
    matched_mfg = "Manufacturer"
    for mfg in sorted(KNOWN_MANUFACTURERS, key=len, reverse=True):
        if re.search(rf"(?<![a-z0-9]){re.escape(mfg.lower())}(?![a-z0-9])", full_str):
            matched_mfg = mfg
            break
    if matched_mfg == "AnswerDrives":
        matched_mfg = "Answer Drives"
    elif matched_mfg == "Manufacturer" and ("solargate" in full_str or "adsolargate" in full_str):
        matched_mfg = "Answer Drives"

    # 2. Infer Category (token-based to prevent substring collisions like 'meter' in 'pyranometer' or 'io' in 'action')
    lower_tokens = set(re.findall(r"[a-z0-9]+", stem.lower()))
    stem_lower = stem.lower()

    category = "Inverter"
    if any(
        k in lower_tokens or k in stem_lower
        for k in (
            "pyranometer",
            "pyranometre",
            "dustiq",
            "smp",
            "weather",
            "meteo",
            "irradiance",
            "sensor",
            "capteur",
        )
    ):
        category = "Sensor"
    elif any(
        k in lower_tokens or k in stem_lower
        for k in ("meter", "compteur", "analyseur", "diris", "em24", "dtsd", "m4m", "lg41")
    ):
        category = "Meter"
    elif any(
        k in lower_tokens or k in stem_lower
        for k in (
            "battery",
            "batterie",
            "bms",
            "bess",
            "storage",
            "rack",
            "cell",
            "dh200y",
            "dh200f",
            "dh100f",
            "dyness",
        )
    ):
        category = "Battery"
    elif any(
        k in lower_tokens or k in stem_lower
        for k in ("smartlogger", "gateway", "passerelle", "sl3000", "ccgx")
    ) or ("logger" in lower_tokens and "smart" in lower_tokens):
        category = "Communication"
    elif (
        "sens_io" in stem_lower
        or "io" in lower_tokens
        or any(k in lower_tokens for k in ("di", "do", "relay"))
    ):
        category = "Io"
    elif any(k in lower_tokens for k in ("inverter", "onduleur", "sun2000", "stp", "pvs", "ktl")):
        category = "Inverter"

    # 3. Infer Model
    if "solargate" in stem_lower:
        clean_model = "Solargate"
    else:
        clean_stem = stem
        if matched_mfg != "Manufacturer":
            clean_stem = re.sub(re.escape(matched_mfg), "", clean_stem, flags=re.IGNORECASE)
        clean_stem = re.sub(
            r"^(INV_|MET_|SEN_|BAT_|COM_|OTH_)", "", clean_stem, flags=re.IGNORECASE
        )
        clean_model = re.sub(r"[_\s]+", "-", clean_stem.strip("_- "))
        if not clean_model:
            clean_model = "Model"

    return matched_mfg, clean_model, category


def _perform_extraction(args: argparse.Namespace) -> Iterator[dict[str, Any]]:
    """
    Validates input arguments and executes multi-format register extraction.

    Args:
        args: Parsed command line arguments.

    Returns:
        Iterator[dict[str, Any]]: Stream of extracted and normalized register dictionaries.

    Raises:
        SystemExit: If input file is missing, unsupported, or contains no registers.
    """
    input_file = getattr(args, "input_file", None)
    if not input_file:
        logging.error("Input file is required.")
        sys.exit(1)
    if not os.path.exists(input_file):
        logging.error(f"Input file not found: {input_file}")
        sys.exit(1)

    ext = os.path.splitext(input_file)[1].lower()
    if ext not in ALLOWED_EXTENSIONS:
        logging.error(
            f"Unsupported file type: {ext}. Supported formats are: .pdf, .xlsx, .xlsm, .xltx, .xltm, .csv, .tsv, .txt, .xml, .json"
        )
        sys.exit(1)

    mapping = {}
    mapping_path = getattr(args, "mapping", None)
    if mapping_path:
        try:
            with open(mapping_path, encoding="utf-8") as f:
                mapping = json.load(f)
        except (OSError, ValueError) as e:
            logging.error(f"Error reading mapping file: {e}")
            sys.exit(1)

    if not isinstance(mapping, dict) or not all(
        isinstance(value, str) and value.strip() for value in mapping.values()
    ):
        raise ValueError("Expected a mapping of field names to nonempty column names")
    extractor = Extractor(mapping)
    extractor.diagnostics = getattr(args, "events", None)
    address_offset = getattr(args, "address_offset", 0)
    pages = getattr(args, "pages", None)
    sheet = getattr(args, "sheet", None)

    if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        raw_data = extractor.extract_from_excel(input_file, sheet)
    elif ext == ".pdf":
        raw_data = extractor.extract_from_pdf(input_file, pages)
    elif ext in {".csv", ".txt", ".tsv"}:
        raw_data = extractor.extract_from_csv(input_file)
    elif ext == ".xml":
        raw_data = extractor.extract_from_xml(input_file)
    elif ext == ".json":
        raw_data = extractor.extract_from_json(input_file)
    else:
        logging.error(f"Unsupported file type: {ext}")
        sys.exit(1)

    has_data, raw_peeked = peek_generator(raw_data)
    if not has_data:
        logging.error("No data extracted.")
        sys.exit(1)

    mapped_gen = extractor.map_and_clean(raw_peeked, address_offset)
    has_regs, mapped_peeked = peek_generator(mapped_gen)
    if not has_regs:
        logging.error("No registers extracted.")
        sys.exit(1)

    return mapped_peeked


def extract_command(args: argparse.Namespace) -> None:
    """
    Subcommand handler for 'extract': parses documentation and outputs an intermediate CSV.

    Args:
        args: Parsed command line arguments.
    """
    output = getattr(args, "output", None)
    _guard_source_output(getattr(args, "input_file", None), output)
    if output and os.path.exists(output) and not getattr(args, "force", False):
        logging.error(f"Output file '{output}' already exists. Use --force to overwrite.")
        sys.exit(1)

    mapped_data = _perform_extraction(args)
    first, mapped_data_iter = peek_generator(mapped_data)
    if not first:
        logging.error("No registers extracted.")
        sys.exit(1)

    fieldnames = [
        "Name",
        "Tag",
        "RegisterType",
        "Address",
        "Type",
        "Factor",
        "Offset",
        "Unit",
        "Action",
        "ScaleFactor",
    ]

    output_context = staged_text_output(output) if output else nullcontext(sys.stdout)
    with output_context as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(
            {field: Generator.sanitize_csv_field(row.get(field, "")) for field in fieldnames}
            for row in mapped_data_iter
        )
    if output:
        logging.info(f"Extraction complete. Saved to {output}")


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


def _plan_sunspec(
    source: str | Path | None,
    output: str | None,
    *,
    mode: str,
    manufacturer: str | None,
    model: str | None,
    category: str | None,
    base: int | None,
    ports: int | None,
    force: bool,
    raw_text: str | None = None,
    protected: tuple[str | None, ...] = (),
    reserved: OutputPaths | None = None,
) -> Callable[[], None] | None:
    """Reserve secondary destinations before publishing the primary definition."""
    if mode == "off":
        return None

    from DefFileGenerator.sunspec import SunSpecDefinitionGenerator, SunSpecRelevanceEvaluator

    decision = SunSpecRelevanceEvaluator().evaluate(
        source_path=source,
        raw_text=raw_text,
        cli_mode=mode,
        manufacturer=manufacturer,
        model=model,
        category=category,
        forced_base_address=base,
        forced_ports=ports,
    )
    if not decision.should_generate:
        logging.info("SunSpec generation skipped: %s", decision.reason)
        return None

    out_dir = Path(output).parent if output else Path("generated_definitions")
    paths = reserved or OutputPaths(Path(p) for p in (source, output, *protected) if p)
    for target in decision.targets:
        paths.reserve(out_dir / (target.output_filename or target.get_default_filename()))

    def publish() -> None:
        generator = SunSpecDefinitionGenerator()
        for target in decision.targets:
            result = generator.generate(
                target,
                output_dir=out_dir,
                pics_doc=decision.pics_doc,
                force_overwrite=force,
            )
            if not result.is_valid:
                raise ValueError(
                    f"SunSpec validation rejected {result.output_path}: {result.issues}"
                )
            if result.register_count:
                logging.info(
                    "SunSpec definition generated: %s (%d registers)",
                    result.output_path.name,
                    result.register_count,
                )

    return publish


def _conversion_sunspec(args: argparse.Namespace, output: str | None) -> Callable[[], None] | None:
    if getattr(args, "template", False):
        return None
    return _plan_sunspec(
        args.input_file,
        output,
        mode=getattr(args, "sunspec", "auto"),
        manufacturer=args.manufacturer,
        model=args.model,
        category=getattr(args, "category", "Inverter"),
        base=getattr(args, "sunspec_base", None),
        ports=getattr(args, "sunspec_ports", None),
        force=getattr(args, "force", False),
        protected=(
            getattr(args, "mapping", None),
            getattr(args, "report", None),
            getattr(args, "diagnostics", None),
        ),
    )


def generate_command(args: argparse.Namespace) -> None:
    """
    Subcommand handler for 'generate': converts an intermediate register CSV into Webdyn format.

    Args:
        args: Parsed command line arguments.
    """
    template = getattr(args, "template", False)
    template_mode = getattr(args, "template_mode", "input")
    m_name = getattr(args, "manufacturer", None)
    m_model = getattr(args, "model", None)
    input_file = getattr(args, "input_file", None)
    output = getattr(args, "output", None)
    _guard_source_output(input_file, output)

    if not template:
        if not m_name or not m_model:
            logging.error("--manufacturer and --model are required for generate command.")
            sys.exit(1)
        if not input_file:
            logging.error("input_file is required for generate command.")
            sys.exit(1)
        if not os.path.exists(input_file):
            logging.error(f"Input file not found: {input_file}")
            sys.exit(1)

    if output and os.path.exists(output) and not getattr(args, "force", False):
        logging.error(f"Output file '{output}' already exists. Use --force to overwrite.")
        sys.exit(1)

    config = GeneratorConfig(
        input_file=input_file,
        output=output,
        manufacturer=m_name or "Manufacturer",
        model=m_model or "Model",
        protocol=getattr(args, "protocol", "Modbus"),
        category=getattr(args, "category", "Inverter"),
        forced_write=getattr(args, "forced_write", ""),
        address_offset=getattr(args, "address_offset", 0),
        template=template,
        template_mode=template_mode,
        strict_validation=True,
        encoding=getattr(args, "encoding", "utf-8"),
        diagnostics=getattr(args, "events", None),
    )
    publish_sunspec = _conversion_sunspec(args, output)
    if run_generator(config) is False:
        logging.error("Definition generation failed.")
        sys.exit(1)

    report_path = getattr(args, "report", None)
    if report_path and output:
        from DefFileGenerator.report_generator import generate_single_definition_report

        generate_single_definition_report(output, output_report_path=report_path)
        logging.info(f"Technical report generated: {report_path}")

    if publish_sunspec:
        publish_sunspec()


def run_command(args: argparse.Namespace) -> None:
    """
    Subcommand handler for 'run': executes end-to-end extraction, generation, and validation.

    Args:
        args: Parsed command line arguments.
    """
    template = getattr(args, "template", False)
    m_name = getattr(args, "manufacturer", None)
    m_model = getattr(args, "model", None)
    input_file = getattr(args, "input_file", None)

    if not template:
        if not m_name or not m_model:
            logging.error("--manufacturer and --model are required for run command.")
            sys.exit(1)
        if not input_file:
            logging.error("input_file is required for run command.")
            sys.exit(1)
        if not os.path.exists(input_file):
            logging.error(f"Input file not found: {input_file}")
            sys.exit(1)

    mapped_data = None
    if not template:
        mapped_data = _perform_extraction(args)
        has_regs, mapped_data = peek_generator(mapped_data)
        if not has_regs:
            logging.error("No registers extracted.")
            sys.exit(1)

    output_file = getattr(args, "output", None)
    if not output_file and not template:
        output_file = _get_default_output(str(m_name or "Manufacturer"), str(m_model or "Model"))

    _guard_source_output(input_file, output_file)

    if output_file and os.path.exists(output_file) and not getattr(args, "force", False):
        logging.error(f"Output file '{output_file}' already exists. Use --force to overwrite.")
        sys.exit(1)

    config = GeneratorConfig(
        input_file=input_file,
        output=output_file,
        manufacturer=m_name or "Manufacturer",
        model=m_model or "Model",
        protocol=getattr(args, "protocol", "Modbus"),
        category=getattr(args, "category", "Inverter"),
        forced_write=getattr(args, "forced_write", ""),
        address_offset=0,  # Already applied during extraction
        template=template,
        template_mode=getattr(args, "template_mode", "input"),
        strict_validation=not getattr(args, "no_validate", False),
        encoding=getattr(args, "encoding", "utf-8"),
        diagnostics=getattr(args, "events", None),
    )
    publish_sunspec = _conversion_sunspec(args, output_file)
    if run_generator(config, input_data=mapped_data) is False:
        logging.error("Definition generation failed.")
        sys.exit(1)

    if output_file and not getattr(args, "no_validate", False) and not template:
        generator = Generator()
        if generator.validate_csv(output_file, strict=True):
            logging.info("Post-generation validation passed.")
            report_path = getattr(args, "report", None)
            if report_path:
                from DefFileGenerator.report_generator import generate_single_definition_report

                generate_single_definition_report(output_file, output_report_path=report_path)
                logging.info(f"Technical report generated: {report_path}")
        else:
            logging.error("Post-generation validation failed.")
            sys.exit(1)

    if publish_sunspec:
        publish_sunspec()


def _convert_single_doc(
    doc: Path,
    output_dir: str,
    protocol: str,
    category_override: str | None,
    mfg_override: str | None,
    do_tag: bool,
    strict: bool,
    force: bool,
    sunspec: str = "auto",
    sunspec_base: int | None = None,
    sunspec_ports: int | None = None,
    reserved: OutputPaths | None = None,
) -> tuple[bool, str, str | None, str]:
    """
    Process a single document within the batch conversion pipeline.

    Returns:
        tuple of (success, doc_name, output_filepath_or_none, detail_message)
    """
    ext = doc.suffix.lower()
    mfg_inferred, model_inferred, cat_inferred = infer_metadata_from_filename(doc)
    mfg = mfg_override or mfg_inferred
    model = model_inferred
    category = category_override or cat_inferred

    out_name = _get_default_output(mfg, model)
    out_file = os.path.join(output_dir, out_name)

    if paths_refer_to_same_file(str(doc), out_file):
        return False, doc.name, None, "Destination aliases the source document."
    ledger = version_ledger_path(out_file)
    if ledger and paths_refer_to_same_file(str(doc), str(ledger)):
        return False, doc.name, None, "Version ledger aliases the source document."
    if os.path.exists(out_file) and not force:
        return False, doc.name, None, "Destination exists. Use --force to overwrite."

    extractor = Extractor()
    generator = Generator()

    try:
        if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
            raw_data = extractor.extract_from_excel(str(doc))
        elif ext == ".pdf":
            raw_data = extractor.extract_from_pdf(str(doc))
        elif ext in {".csv", ".txt", ".tsv"}:
            raw_data = extractor.extract_from_csv(str(doc))
        elif ext == ".xml":
            raw_data = extractor.extract_from_xml(str(doc))
        elif ext == ".json":
            raw_data = extractor.extract_from_json(str(doc))
        else:
            return False, doc.name, None, f"Unsupported file extension: {ext}"

        has_data, peeked = peek_generator(raw_data)
        if not has_data:
            return False, doc.name, None, "No register tables found."

        mapped_data = extractor.map_and_clean(peeked, address_offset=0)
        has_mapped, mapped_peeked = peek_generator(mapped_data)
        if not has_mapped:
            return False, doc.name, None, "No registers mapped."

        # Keep the existing file intact through enrichment and final validation.
        with tempfile.TemporaryDirectory(dir=output_dir, prefix=".batch-") as stage:
            candidate = os.path.join(stage, out_name)
            config = GeneratorConfig(
                input_file=str(doc),
                output=candidate,
                manufacturer=mfg,
                model=model,
                protocol=protocol,
                category=category,
                strict_validation=strict,
                encoding="utf-8",
            )
            if not run_generator(config, input_data=mapped_peeked):
                return False, doc.name, None, "Generation failed."

            if do_tag:
                from DefFileGenerator.knowledge_miner import enrich_definition_file

                enrich_definition_file(candidate, candidate, equipment_type=category)

            val_rep = generator.validate_csv_detailed(candidate, strict=strict)
            if not val_rep.is_valid:
                return (
                    False,
                    doc.name,
                    None,
                    "Strict validation rejected definition." if strict else "Validation failed.",
                )
            publish_sunspec = _plan_sunspec(
                doc,
                out_file,
                mode=sunspec,
                manufacturer=mfg,
                model=model,
                category=category,
                base=sunspec_base,
                ports=sunspec_ports,
                force=force,
                reserved=reserved,
            )
            if force:
                _atomic_replace(str(candidate), str(out_file))
            else:
                # A second writer may have won the race during conversion.
                try:
                    os.link(candidate, out_file)
                except FileExistsError:
                    return False, doc.name, None, "Destination exists. Use --force to overwrite."
                except OSError as link_exc:
                    if link_exc.errno not in (
                        errno.EPERM,
                        errno.EXDEV,
                        errno.ENOTSUP,
                        errno.EOPNOTSUPP,
                        errno.EINVAL,
                    ):
                        raise
                    try:
                        fd = os.open(out_file, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o666)
                    except FileExistsError:
                        return (
                            False,
                            doc.name,
                            None,
                            "Destination exists. Use --force to overwrite.",
                        )
                    try:
                        with open(candidate, "rb") as src_f, os.fdopen(fd, "wb") as dst_f:
                            shutil.copyfileobj(src_f, dst_f)
                    except Exception:
                        with suppress(OSError):
                            os.unlink(out_file)
                        raise

        from DefFileGenerator.versioning import sync_versioning_for_output

        with _VERSION_LOCK:
            sync_versioning_for_output(out_file)
        if publish_sunspec:
            publish_sunspec()

        return True, doc.name, out_file, f"OK: {val_rep.register_count} registers"
    except Exception as e:
        return False, doc.name, None, f"Exception: {e}"


def batch_process_file(
    doc: Path | str,
    output_dir: str | Path,
    protocol: str = "Modbus",
    category_override: str | None = None,
    mfg_override: str | None = None,
    do_tag: bool = True,
    strict: bool = False,
    force: bool = False,
    *,
    _reserved: OutputPaths | None = None,
) -> dict[str, Any]:
    """
    Process a single document within the batch conversion pipeline, returning a result dict.

    Returns:
        dict with status ('success' | 'skipped' | 'failed'), name, output, detail, and error.
    """
    p_doc = Path(doc)
    p_out = str(output_dir)
    success, doc_name, out_file, detail = _convert_single_doc(
        p_doc,
        p_out,
        protocol,
        category_override,
        mfg_override,
        do_tag,
        strict,
        force,
        reserved=_reserved,
    )
    status = (
        "success"
        if success
        else ("skipped" if detail.startswith("Destination exists.") else "failed")
    )
    return {
        "status": status,
        "name": doc_name,
        "output": out_file,
        "detail": detail,
        "error": detail if not success and status != "skipped" else None,
    }


def _batch_destinations(
    files: list[Path],
    output_dir: Path,
    manufacturer: str | None,
    report: str | Path | None,
    consolidate: bool,
) -> OutputPaths:
    """Preflight both batch entry points before any worker can publish."""
    paths = OutputPaths(files)
    paths.reserve(report)
    paths.reserve(version_ledger_path(output_dir / "definition.csv"))
    if report and Path(report).exists():
        OutputPaths(iter_definition_csvs(output_dir)).reserve(report)
    root = output_dir.resolve()
    names: set[str] = set()
    for doc in files:
        # Consolidation can relocate or remove any CSV already in the output tree.
        if consolidate and (
            doc.resolve().is_relative_to(root) or doc.parent.resolve().is_relative_to(root)
        ):
            raise ValueError(f"Ambiguous consolidation directory contains input: {doc}")
        brand, model, _ = infer_metadata_from_filename(doc)
        name = _get_default_output(manufacturer or brand, model)
        if name.casefold() in names:
            raise ValueError(f"Ambiguous batch destination for {doc}: {name}")
        paths.reserve(output_dir / name)
        names.add(name.casefold())
    return paths


def batch_command(args: argparse.Namespace) -> None:
    """
    Subcommand handler for 'batch': processes a directory of documentation files
    (PDF, Excel, CSV, XML) and generates validated WebdynSunPM definition files.

    Supports recursive subdirectory scanning (--recursive/-r) and multi-threaded
    parallel worker execution (--jobs/-j).

    Args:
        args: Parsed command line arguments.
    """
    input_dir = getattr(args, "input_dir", None)
    if not input_dir or not os.path.exists(input_dir):
        logging.error(f"Input directory not found: {input_dir}")
        sys.exit(1)

    output_dir = getattr(args, "output_dir", None) or "generated_definitions"
    os.makedirs(output_dir, exist_ok=True)

    protocol = getattr(args, "protocol", "Modbus")
    category_override = getattr(args, "category", None)
    mfg_override = getattr(args, "manufacturer", None)
    do_tag = getattr(args, "tag", False)
    strict = getattr(args, "strict", False)
    force = getattr(args, "force", False)
    sunspec = getattr(args, "sunspec", "auto")
    sunspec_base = getattr(args, "sunspec_base", None)
    sunspec_ports = getattr(args, "sunspec_ports", None)
    report_path = getattr(args, "report", None)
    recursive = getattr(args, "recursive", False)
    jobs = getattr(args, "jobs", 1)
    if type(jobs) is not int or not 1 <= jobs <= 32:
        logging.error("--jobs must be between 1 and 32.")
        sys.exit(1)

    p = Path(input_dir)
    if p.is_file():
        supported_files = [p]
    else:
        candidates = p.rglob("*") if recursive else p.iterdir()
        supported_files = sorted(
            path
            for path in candidates
            if path.suffix.lower() in ALLOWED_EXTENSIONS
            and path.is_file()
            and (path.suffix.lower() != ".txt" or is_delimited_text(path))
        )

    if not supported_files:
        logging.error(f"No supported documentation files found in '{input_dir}'.")
        sys.exit(1)

    try:
        reserved = _batch_destinations(
            supported_files,
            Path(output_dir),
            mfg_override,
            report_path,
            getattr(args, "consolidate", False),
        )
    except ValueError as exc:
        logging.error("%s", exc)
        sys.exit(1)

    logging.info(
        f"Found {len(supported_files)} file(s) to process in '{input_dir}' "
        f"(recursive={recursive}, jobs={jobs})."
    )

    success_count = 0
    skip_count = 0
    fail_count = 0
    generated_paths: list[str] = []

    def convert(path: Path) -> tuple[bool, str, str | None, str]:
        return _convert_single_doc(
            path,
            output_dir,
            protocol,
            category_override,
            mfg_override,
            do_tag,
            strict,
            force,
            sunspec,
            sunspec_base,
            sunspec_ports,
            reserved,
        )

    def results() -> Iterator[tuple[bool, str, str | None, str]]:
        if jobs == 1 or len(supported_files) == 1:
            for doc in supported_files:
                yield convert(doc)
            return
        with concurrent.futures.ThreadPoolExecutor(max_workers=jobs) as pool:
            # At most one group of workers is outstanding on cancellation.
            for start in range(0, len(supported_files), jobs):
                pending = {
                    pool.submit(convert, doc): doc for doc in supported_files[start : start + jobs]
                }
                for future in concurrent.futures.as_completed(pending):
                    try:
                        yield future.result()
                    except Exception as exc:
                        yield False, pending[future].name, None, f"Exception: {exc}"

    for idx, (success, doc_name, out_file, detail) in enumerate(results(), start=1):
        if success and out_file:
            success_count += 1
            generated_paths.append(out_file)
            logging.info(f"[{idx}/{len(supported_files)}] OK: {doc_name} -> {detail}")
        elif detail.startswith("Destination exists."):
            skip_count += 1
            logging.info(f"[{idx}/{len(supported_files)}] SKIPPED: {doc_name}: {detail}")
        else:
            fail_count += 1
            logging.warning(f"[{idx}/{len(supported_files)}] {doc_name}: {detail}")

    logging.info(
        f"Batch conversion completed: {success_count} succeeded, {skip_count} skipped, {fail_count} failed."
    )

    if getattr(args, "consolidate", False) and generated_paths:
        from DefFileGenerator.range_consolidator import consolidate_directory

        cons_stats = consolidate_directory(Path(output_dir), generate_ini=True)
        logging.info(f"Range consolidation completed: {cons_stats}")

    if report_path and generated_paths:
        from DefFileGenerator.report_generator import generate_directory_technical_report

        generate_directory_technical_report(output_dir, output_report_path=report_path)
        logging.info(f"Batch technical report generated: {report_path}")

    if fail_count > 0:
        sys.exit(1)


def discover_command(args: argparse.Namespace) -> None:
    """
    Subcommand handler for 'discover': autonomously discovers manufacturer Modbus docs,
    extracts registers, normalizes semantics, validates against 5 Pillars, and exports target CSV.

    Args:
        args: Parsed command line arguments.
    """
    import asyncio

    from DefFileGenerator.discovery.document_fetcher import MAX_DOWNLOAD_BYTES
    from DefFileGenerator.discovery.models import ExportTarget
    from DefFileGenerator.discovery.orchestrator import WorkflowOrchestrator

    orchestrator = WorkflowOrchestrator()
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
    if not target.is_dir():
        logging.error(f"Catalog directory not found: {target}")
        sys.exit(1)

    as_json = bool(getattr(args, "json", False))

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
        for entry in search_res.entries:
            ini_flag = "INI" if entry.has_ini else "NO-INI"
            src_flag = f"sources={len(entry.source_documents)}"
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


def _run_cli(argv: list[str] | None = None) -> None:
    """
    Parses CLI arguments and dispatches to the corresponding command handler.

    Args:
        argv: List of command line arguments (defaults to sys.argv[1:]).
    """
    if argv is None:
        argv = sys.argv[1:]
    else:
        if argv and (
            argv[0].endswith("main.py")
            or argv[0].endswith("doc_to_webdyn.py")
            or argv[0] == "main.py"
            or argv[0] == "doc_to_webdyn.py"
        ):
            argv = argv[1:]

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
    parser_extract.add_argument("input_file", help="Source file (PDF/Excel/CSV/XML)")
    parser_extract.add_argument("-o", "--output", help="Output CSV")
    parser_extract.add_argument("--mapping", help="Mapping JSON")
    parser_extract.add_argument("--sheet", help="Excel sheet")
    parser_extract.add_argument("--pages", help="PDF pages")
    parser_extract.add_argument("--address-offset", type=int, default=0, help="Address offset")
    parser_extract.add_argument("--force", action="store_true", help="Force overwrite output file")

    # Generate
    parser_generate = subparsers.add_parser("generate", help="Generate definition from CSV")
    add_common_flags(parser_generate)
    add_sunspec_flags(parser_generate)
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
    parser_run.add_argument("input_file", nargs="?", help="Source file (PDF/Excel/CSV/XML)")
    parser_run.add_argument("-o", "--output", help="Output definition CSV")
    parser_run.add_argument("--manufacturer", help="Manufacturer name")
    parser_run.add_argument("--model", help="Model name")
    parser_run.add_argument("--template", action="store_true", help="Generate template")
    parser_run.add_argument("--template-mode", choices=["input", "definition"], default="input")
    parser_run.add_argument("--mapping", help="Mapping JSON")
    parser_run.add_argument("--sheet", help="Excel sheet")
    parser_run.add_argument("--pages", help="PDF pages")
    parser_run.add_argument("--protocol", default="Modbus")
    parser_run.add_argument("--category", default="Inverter")
    parser_run.add_argument("--forced-write", default="")
    parser_run.add_argument("--address-offset", type=int, default=0, help="Address offset")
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

    for sub in (parser_extract, parser_run, parser_generate, parser_validate):
        sub.add_argument(
            "--diagnostics",
            metavar="PATH",
            help="Save structured JSON events, including failed conversions",
        )
    args = parser.parse_args(argv)

    if getattr(args, "gui", False) or args.command == "gui":
        from DefFileGenerator.gui import main as gui_main

        gui_main()
        sys.exit(0)

    if getattr(args, "web", False) or args.command == "web":
        from web.app import run_server

        host = getattr(args, "host", "127.0.0.1")
        port = getattr(args, "port", 8000)
        open_browser = getattr(args, "open", False)
        run_server(host=host, port=port, open_browser=open_browser)
        sys.exit(0)

    if not args.command:
        parser.print_help()
        sys.exit(2)

    verbose = getattr(args, "verbose", False)
    quiet = getattr(args, "quiet", False)
    setup_logging(verbose=verbose, quiet=quiet)

    # Validate pages/sheet parameters depending on input file type
    input_file = getattr(args, "input_file", None)
    if input_file:
        ext = os.path.splitext(input_file)[1].lower()
        if getattr(args, "pages", None) and ext != ".pdf":
            logging.warning("--pages is only applicable for PDF files. Ignoring.")
        if getattr(args, "sheet", None) and ext not in (
            ".xlsx",
            ".xlsm",
            ".xltx",
            ".xltm",
        ):
            logging.warning("--sheet is only applicable for Excel files. Ignoring.")

    if args.command == "discover":
        discover_command(args)
    elif args.command in {"extract", "validate", "generate", "run"}:
        handler = {
            "extract": extract_command,
            "validate": validate_command,
            "generate": generate_command,
            "run": run_command,
        }[args.command]
        dest = getattr(args, "output", None)
        if (
            not dest
            and args.command == "run"
            and not args.template
            and args.manufacturer
            and args.model
        ):
            dest = _get_default_output(args.manufacturer, args.model)
        report = getattr(args, "report", None)
        if dest and args.command in {"run", "generate"} and not args.template:
            ledger = version_ledger_path(dest)
            if ledger:
                for path in (
                    input_file,
                    getattr(args, "mapping", None),
                    dest,
                    report,
                    args.diagnostics,
                ):
                    _guard_source_output(path, str(ledger))
        for source in (input_file, getattr(args, "mapping", None)):
            for target in (dest, report, args.diagnostics):
                _guard_source_output(source, target)
        _guard_source_output(dest, report)
        _guard_source_output(dest, args.diagnostics)
        _guard_source_output(report, args.diagnostics)
        if not args.diagnostics:
            handler(args)
            return
        if os.path.exists(args.diagnostics) and not getattr(args, "force", False):
            raise ValueError("Diagnostics destination already exists")
        args.events = []
        success = False
        with staged_text_output(args.diagnostics) as stream:
            try:
                handler(args)
                success = True
            except (Exception, SystemExit) as exc:
                args.events.append(
                    dict(code="COMMAND_FAILED", message=str(exc), line=0, field="command")
                )
                failure = exc
            json.dump(dict(success=success, events=args.events), stream, indent=2, allow_nan=False)
        if not success:
            raise failure
    elif args.command == "report":
        report_command(args)
    elif args.command == "tag":
        tag_command(args)
    elif args.command == "audit":
        audit_command(args)
    elif args.command == "train":
        train_command(args)
    elif args.command == "batch":
        batch_command(args)
    elif args.command == "commit":
        commit_command(args)
    elif args.command in ("history", "log"):
        history_command(args)
    elif args.command == "diff":
        diff_command(args)
    elif args.command == "restore":
        restore_command(args)
    elif args.command == "duplicates":
        duplicates_command(args)
    elif args.command == "consolidate":
        consolidate_command(args)
    elif args.command == "catalog":
        catalog_command(args)


def main(args: list[str] | None = None) -> None:
    """
    Main entrypoint invoked when executing `deffilegen` or `python -m DefFileGenerator.main`.

    Args:
        args: Optional list of argument strings.
    """
    try:
        _run_cli(args)
    except KeyboardInterrupt:
        sys.exit(130)
    except SystemExit:
        raise
    except Exception as e:
        logging.error(f"Unexpected error: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
