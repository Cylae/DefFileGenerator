#!/usr/bin/env python3
"""Conversion CLI commands: extract, generate, run, and batch."""

from __future__ import annotations

import argparse
import concurrent.futures
import csv
import errno
import json
import logging
import os
import shutil
import sys
import tempfile
from collections.abc import Callable, Iterator
from contextlib import nullcontext, suppress
from pathlib import Path
from typing import Any

from DefFileGenerator.def_gen import (
    Generator,
    GeneratorConfig,
    peek_generator,
    run_generator,
)
from DefFileGenerator.extractor import (
    SUPPORTED_EXTRACT_EXTENSIONS,
    ExtractionError,
    Extractor,
    is_delimited_text,
)
from DefFileGenerator.io_utils import (
    OutputPaths,
    _atomic_replace,
    atomic_copy_file,
    iter_definition_csvs,
    paths_refer_to_same_file,
    staged_text_output,
    version_ledger_path,
)

from .metadata import (
    _VERSION_LOCK,
    ALLOWED_EXTENSIONS,
    _get_default_output,
    _guard_source_output,
    infer_metadata_from_filename,
)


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
    supported_exts = ALLOWED_EXTENSIONS or SUPPORTED_EXTRACT_EXTENSIONS
    if ext not in supported_exts:
        supported_fmt = ", ".join(sorted(supported_exts))
        logging.error(f"Unsupported file type: {ext}. Supported formats are: {supported_fmt}")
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
    enable_ocr = bool(getattr(args, "ocr", False))

    try:
        raw_data = extractor.extract_file(
            input_file,
            sheet_name=sheet,
            pages=pages,
            enable_ocr=enable_ocr,
        )
        has_data, raw_peeked = peek_generator(raw_data)
    except ExtractionError as exc:
        logging.error(f"{exc}")
        sys.exit(1)

    if not has_data:
        logging.error("No data extracted.")
        sys.exit(1)

    try:
        mapped_gen = extractor.map_and_clean(
            raw_peeked,
            address_offset,
            canonical_tags=getattr(args, "canonical_tags", False),
            address_convention=getattr(args, "address_convention", "none"),
        )
        has_regs, mapped_peeked = peek_generator(mapped_gen)
    except ExtractionError as exc:
        logging.error(f"{exc}")
        sys.exit(1)

    if not has_regs:
        logging.error("No registers extracted.")
        sys.exit(1)

    return mapped_peeked


def extract_command(
    args: argparse.Namespace,
    *,
    perform_extraction_fn: Callable[[argparse.Namespace], Iterator[dict[str, Any]]] | None = None,
) -> None:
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

    extract_fn = _perform_extraction if perform_extraction_fn is None else perform_extraction_fn
    mapped_data = extract_fn(args)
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


def _conversion_sunspec(
    args: argparse.Namespace, output: str | None, *, reserved: OutputPaths | None = None
) -> Callable[[], None] | None:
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
        reserved=reserved,
        protected=(
            getattr(args, "mapping", None),
            getattr(args, "report", None),
            getattr(args, "diagnostics", None),
        ),
    )


def generate_command(
    args: argparse.Namespace,
    *,
    run_generator_fn: Callable[..., Any] | None = None,
) -> None:
    """
    Subcommand handler for 'generate': converts an intermediate register CSV into Webdyn format.

    Args:
        args: Parsed command line arguments.
    """
    gen_fn = run_generator if run_generator_fn is None else run_generator_fn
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
        address_convention=getattr(args, "address_convention", "none"),
        byte_order=getattr(args, "byte_order", None),
        sort_registers=getattr(args, "sort_registers", False),
        deduplicate_policy=getattr(args, "deduplicate", "warn"),
        canonicalize_units=getattr(args, "canonicalize_units", False),
        extract_units_from_name=getattr(args, "extract_units_from_name", False),
    )
    publish_sunspec = _conversion_sunspec(args, output)
    if gen_fn(config) is False:
        logging.error("Definition generation failed.")
        sys.exit(1)

    report_path = getattr(args, "report", None)
    if report_path and output:
        from DefFileGenerator.report_generator import generate_single_definition_report

        generate_single_definition_report(output, output_report_path=report_path)
        logging.info(f"Technical report generated: {report_path}")

    if publish_sunspec:
        publish_sunspec()


def _parse_export_targets(raw_targets: Any) -> tuple[str, ...]:
    if not raw_targets:
        return ()
    from DefFileGenerator.core.backends.base import BackendRegistry

    registry = BackendRegistry.default()
    parsed: list[str] = []
    for item in raw_targets:
        for part in str(item).split(","):
            token = part.strip()
            if not token:
                continue
            resolved = registry.resolve_name(token)
            if resolved not in parsed:
                parsed.append(resolved)
    return tuple(parsed)


def _run_with_exports(
    args: argparse.Namespace,
    config: GeneratorConfig,
    gen_fn: Callable[..., Any],
    mapped_data: Iterator[dict[str, Any]] | None,
    output: str,
) -> Callable[[], None] | None:
    """Stage generation until every requested backend has reserved its outputs."""
    from dataclasses import replace

    from DefFileGenerator.core.backends.base import BackendContext, BackendRegistry
    from DefFileGenerator.core.compiler import plan_backend_writes, publish_backend_writes
    from DefFileGenerator.core.ir import ir_from_csv_text
    from DefFileGenerator.versioning import sync_versioning_for_output

    csv_path = Path(output)
    targets = _parse_export_targets(args.export_targets)
    reserved = OutputPaths(
        Path(p)
        for p in (
            args.input_file,
            getattr(args, "mapping", None),
            getattr(args, "report", None),
            getattr(args, "diagnostics", None),
        )
        if p
    )
    reserved.reserve(csv_path)
    reserved.reserve(version_ledger_path(csv_path))
    publish_sunspec = _conversion_sunspec(args, output, reserved=reserved)
    with tempfile.TemporaryDirectory(prefix="dfg_run_") as stage:
        candidate = Path(stage) / "definition.csv"
        if gen_fn(replace(config, output=str(candidate)), input_data=mapped_data) is False:
            raise ValueError("Definition generation failed.")
        with candidate.open(encoding=config.encoding, newline="") as stream:
            csv_text = stream.read()
        ir = ir_from_csv_text(csv_text)
        ctx = BackendContext(csv_content=csv_text, filename_stem=csv_path.stem)
        results = BackendRegistry.default().export_many(ir, targets, context=ctx)
        for name, result in results.items():
            if not result.success:
                raise ValueError(f"Export target {name!r} failed: {result.diagnostics}")
        writes = plan_backend_writes(
            results,
            Path(getattr(args, "export_dir", None) or csv_path.parent),
            reserved,
            target_csv=csv_path,
            overwrite=getattr(args, "force", False),
        )
        atomic_copy_file(candidate, csv_path)
        sync_versioning_for_output(csv_path)
        publish_backend_writes(writes)
    return publish_sunspec


def run_command(
    args: argparse.Namespace,
    *,
    perform_extraction_fn: Callable[[argparse.Namespace], Iterator[dict[str, Any]]] | None = None,
    run_generator_fn: Callable[..., Any] | None = None,
    infer_metadata_fn: Callable[[str | Path], tuple[str, str, str]] | None = None,
) -> None:
    """
    Subcommand handler for 'run': executes end-to-end extraction, generation, and validation.

    Args:
        args: Parsed command line arguments.
    """
    gen_fn = run_generator if run_generator_fn is None else run_generator_fn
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
        # Resolve the address convention before applying the offset in the generator.
        extract = _perform_extraction if perform_extraction_fn is None else perform_extraction_fn
        extraction_args = argparse.Namespace(**vars(args))
        extraction_args.address_offset = 0
        mapped_data = extract(extraction_args)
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
        address_offset=getattr(args, "address_offset", 0),
        template=template,
        template_mode=getattr(args, "template_mode", "input"),
        strict_validation=not getattr(args, "no_validate", False),
        encoding=getattr(args, "encoding", "utf-8"),
        diagnostics=getattr(args, "events", None),
        address_convention=getattr(args, "address_convention", "none"),
        byte_order=getattr(args, "byte_order", None),
        sort_registers=getattr(args, "sort_registers", False),
        deduplicate_policy=getattr(args, "deduplicate", "warn"),
        canonicalize_units=getattr(args, "canonicalize_units", False),
        extract_units_from_name=getattr(args, "extract_units_from_name", False),
    )
    if output_file and not template and getattr(args, "export_targets", None):
        publish_sunspec = _run_with_exports(args, config, gen_fn, mapped_data, output_file)
    else:
        publish_sunspec = _conversion_sunspec(args, output_file)
        if gen_fn(config, input_data=mapped_data) is False:
            logging.error("Definition generation failed.")
            sys.exit(1)

    out_encoding = getattr(args, "encoding", "utf-8") or "utf-8"
    if output_file and not getattr(args, "no_validate", False) and not template:
        generator = Generator()
        is_utf8 = out_encoding.strip().lower().replace("_", "-") in {"utf-8", "utf8"}
        valid_out = (
            generator.validate_csv(output_file, strict=True)
            if is_utf8
            else generator.validate_csv(output_file, strict=True, encoding=out_encoding)
        )
        if valid_out:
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
    *,
    perform_extraction_fn: Callable[[argparse.Namespace], Iterator[dict[str, Any]]] | None = None,
    run_generator_fn: Callable[..., Any] | None = None,
    infer_metadata_fn: Callable[[str | Path], tuple[str, str, str]] | None = None,
) -> tuple[bool, str, str | None, str]:
    """
    Process a single document within the batch conversion pipeline.

    Returns:
        tuple of (success, doc_name, output_filepath_or_none, detail_message)
    """
    gen_fn = run_generator if run_generator_fn is None else run_generator_fn
    infer_fn = infer_metadata_from_filename if infer_metadata_fn is None else infer_metadata_fn
    ext = doc.suffix.lower()
    mfg_inferred, model_inferred, cat_inferred = infer_fn(doc)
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
        if ext not in ALLOWED_EXTENSIONS:
            return False, doc.name, None, f"Unsupported file extension: {ext}"
        raw_data = extractor.extract_file(str(doc))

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
            if not gen_fn(config, input_data=mapped_peeked):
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
    perform_extraction_fn: Callable[[argparse.Namespace], Iterator[dict[str, Any]]] | None = None,
    run_generator_fn: Callable[..., Any] | None = None,
    infer_metadata_fn: Callable[[str | Path], tuple[str, str, str]] | None = None,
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
    *,
    infer_metadata_fn: Callable[[str | Path], tuple[str, str, str]] | None = None,
) -> OutputPaths:
    """Preflight both batch entry points before any worker can publish."""
    infer_fn = infer_metadata_from_filename if infer_metadata_fn is None else infer_metadata_fn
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
        brand, model, _ = infer_fn(doc)
        name = _get_default_output(manufacturer or brand, model)
        if name.casefold() in names:
            raise ValueError(f"Ambiguous batch destination for {doc}: {name}")
        paths.reserve(output_dir / name)
        names.add(name.casefold())
    return paths


def batch_command(
    args: argparse.Namespace,
    *,
    perform_extraction_fn: Callable[[argparse.Namespace], Iterator[dict[str, Any]]] | None = None,
    run_generator_fn: Callable[..., Any] | None = None,
    infer_metadata_fn: Callable[[str | Path], tuple[str, str, str]] | None = None,
) -> None:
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


def compile_command(args: argparse.Namespace) -> None:
    """Subcommand handler for 'compile': unified extraction, protocol-intel, INI packing, scorecard & loopback."""
    from DefFileGenerator.core.compiler import (
        CompileOptions,
        DefinitionCompiler,
        OutputCollisionError,
    )

    input_file = getattr(args, "input_file", None)
    if not input_file or not os.path.exists(input_file):
        logging.error(f"Input file not found: {input_file}")
        sys.exit(1)

    m_name = getattr(args, "manufacturer", "Manufacturer")
    m_model = getattr(args, "model", "Model")
    output_csv = getattr(args, "output", None) or _get_default_output(m_name, m_model)
    output_ini = getattr(args, "emit_ini", None)
    scorecard_json = getattr(args, "scorecard_json", None)

    for target in (output_csv, output_ini, scorecard_json):
        if target:
            _guard_source_output(input_file, target)
            _guard_source_output(getattr(args, "mapping", None), target)
            if os.path.exists(target) and not getattr(args, "force", False):
                logging.error(f"Output file '{target}' already exists. Use --force to overwrite.")
                sys.exit(1)
    distinct_outputs = [p for p in (output_csv, output_ini, scorecard_json) if p]
    for i, first_out in enumerate(distinct_outputs):
        for second_out in distinct_outputs[i + 1 :]:
            if paths_refer_to_same_file(first_out, second_out):
                logging.error("Compile output destinations (CSV, INI, scorecard) must be distinct.")
                sys.exit(1)

    mapping: dict[str, str] | None = None
    mapping_path = getattr(args, "mapping", None)
    if mapping_path:
        try:
            with open(mapping_path, encoding="utf-8") as f:
                loaded = json.load(f)
            if not isinstance(loaded, dict) or not all(
                isinstance(v, str) and v.strip() for v in loaded.values()
            ):
                raise ValueError("Expected mapping JSON object of field -> non-empty column name")
            mapping = loaded
        except (OSError, ValueError) as exc:
            logging.error(f"Error reading mapping file: {exc}")
            sys.exit(1)

    try:
        export_targets = _parse_export_targets(getattr(args, "export_targets", None))
    except ValueError as exc:
        logging.error(f"Invalid export target: {exc}")
        sys.exit(1)

    export_dir_arg = getattr(args, "export_dir", None)
    export_dir = export_dir_arg or (str(Path(output_csv).parent) if export_targets else None)

    options = CompileOptions(
        manufacturer=m_name,
        model=m_model,
        protocol=getattr(args, "protocol", "Modbus"),
        category=getattr(args, "category", "Inverter"),
        forced_write=getattr(args, "forced_write", ""),
        address_offset=getattr(args, "address_offset", 0),
        address_convention=getattr(args, "address_convention", "none"),
        byte_order=getattr(args, "byte_order", None),
        sort_registers=getattr(args, "sort_registers", False),
        deduplicate_policy=getattr(args, "deduplicate", "warn"),
        canonicalize_units=getattr(args, "canonicalize_units", False),
        extract_units_from_name=getattr(args, "extract_units_from_name", False),
        canonical_tags=getattr(args, "canonical_tags", True),
        auto_tag=not getattr(args, "no_tag", False),
        strict_validation=not getattr(args, "no_validate", False),
        encoding=getattr(args, "encoding", "utf-8"),
        sheet_name=getattr(args, "sheet", None),
        pages=getattr(args, "pages", None),
        enable_ocr=bool(getattr(args, "ocr", False)),
        mapping=mapping,
        emit_classic_ini=bool(output_ini),
        ini_split_64bit=not getattr(args, "no_split_64bit", False),
        ini_optimize=not getattr(args, "no_ini_optimize", False),
        ini_max_gap=getattr(args, "ini_max_gap", 4),
        ini_max_read_regs=getattr(args, "ini_max_read_regs", 64),
        verify_loopback=getattr(args, "verify_loopback", False),
        export_targets=export_targets,
        include_pdf=getattr(args, "include_pdf", False),
    )

    try:
        res = DefinitionCompiler().compile_file(
            input_file,
            options,
            output_csv=output_csv,
            output_ini=output_ini,
            export_dir=export_dir,
            overwrite=bool(getattr(args, "force", False)),
            _protected_paths=tuple(
                path
                for path in (mapping_path, scorecard_json, getattr(args, "diagnostics", None))
                if path
            ),
        )
    except OutputCollisionError:
        raise
    except (OSError, ValueError, ExtractionError) as exc:
        if isinstance(exc, ExtractionError) and exc.code:
            diag_events = getattr(args, "events", None)
            if diag_events is not None:
                diag_events.append(
                    {
                        "line": 0,
                        "code": exc.code,
                        "field": "input_file",
                        "message": str(exc),
                    }
                )
        logging.error(f"Compilation failed: {exc}")
        sys.exit(1)

    events = getattr(args, "events", None)
    if events is not None:
        events.extend(res.diagnostics)
        for iss in res.validation.issues:
            events.append(
                {
                    "line": iss.line,
                    "code": iss.code,
                    "field": iss.field,
                    "message": iss.message,
                    "severity": iss.severity,
                }
            )

    if scorecard_json:
        with staged_text_output(scorecard_json, encoding="utf-8") as fp:
            fp.write(json.dumps(res.to_summary_dict(), indent=2))

    summary_parts = [
        f"registers={res.register_count}",
        f"grade={res.scorecard.grade} ({res.scorecard.score}/100)",
    ]
    if res.ini_stats is not None:
        summary_parts.append(
            f"ini_reqs={res.ini_stats['request_count']} ({res.ini_stats['packing_efficiency_pct']}% packed)"
        )
    if res.loopback is not None:
        summary_parts.append(
            f"loopback={'PASS' if res.loopback.get('passed') else 'FAIL'} ({res.loopback.get('csv_signals_verified', 0)} CSV)"
        )
    logging.info("Compiled %s: %s", output_csv, ", ".join(summary_parts))

    if not res.success:
        sys.exit(1)
