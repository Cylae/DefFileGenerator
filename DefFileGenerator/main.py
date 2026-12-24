#!/usr/bin/env python3
"""
Primary Command Line Interface for WebdynSunPM Definition Tool (V2 Facade).

Delegates CLI commands, metadata helpers, and argument parsing to ``DefFileGenerator.cli.*``
while preserving every historical import symbol and monkeypatch hook.
"""

from __future__ import annotations

import argparse
import sys
from collections.abc import Iterator
from pathlib import Path
from typing import Any

# Ensure parent directory is in sys.path to support direct and packaged executions
_PKG_PARENT = str(Path(__file__).resolve().parent.parent)
if _PKG_PARENT not in sys.path:
    sys.path.insert(0, _PKG_PARENT)

from DefFileGenerator._version import __version__ as __version__  # noqa: E402
from DefFileGenerator.cli import commands_convert as _commands_convert  # noqa: E402
from DefFileGenerator.cli import parser as _parser  # noqa: E402
from DefFileGenerator.cli.commands_catalog import (  # noqa: E402
    catalog_command as catalog_command,
)
from DefFileGenerator.cli.commands_catalog import (  # noqa: E402
    commit_command as commit_command,
)
from DefFileGenerator.cli.commands_catalog import (  # noqa: E402
    consolidate_command as consolidate_command,
)
from DefFileGenerator.cli.commands_catalog import (  # noqa: E402
    diff_command as diff_command,
)
from DefFileGenerator.cli.commands_catalog import (  # noqa: E402
    discover_command as discover_command,
)
from DefFileGenerator.cli.commands_catalog import (  # noqa: E402
    duplicates_command as duplicates_command,
)
from DefFileGenerator.cli.commands_catalog import (  # noqa: E402
    history_command as history_command,
)
from DefFileGenerator.cli.commands_catalog import (  # noqa: E402
    report_command as report_command,
)
from DefFileGenerator.cli.commands_catalog import (  # noqa: E402
    restore_command as restore_command,
)
from DefFileGenerator.cli.commands_convert import (  # noqa: E402
    _conversion_sunspec as _conversion_sunspec,
)
from DefFileGenerator.cli.commands_convert import (  # noqa: E402
    _plan_sunspec as _plan_sunspec,
)
from DefFileGenerator.cli.commands_convert import (  # noqa: E402
    compile_command as compile_command,
)
from DefFileGenerator.cli.commands_quality import (  # noqa: E402
    audit_command as audit_command,
)
from DefFileGenerator.cli.commands_quality import (  # noqa: E402
    tag_command as tag_command,
)
from DefFileGenerator.cli.commands_quality import (  # noqa: E402
    train_command as train_command,
)
from DefFileGenerator.cli.commands_quality import (  # noqa: E402
    validate_command as validate_command,
)
from DefFileGenerator.cli.metadata import (  # noqa: E402
    _VERSION_LOCK as _VERSION_LOCK,
)
from DefFileGenerator.cli.metadata import (  # noqa: E402
    ALLOWED_EXTENSIONS as ALLOWED_EXTENSIONS,
)
from DefFileGenerator.cli.metadata import (  # noqa: E402
    KNOWN_MANUFACTURERS as KNOWN_MANUFACTURERS,
)
from DefFileGenerator.cli.metadata import (  # noqa: E402
    RE_SLUGIFY as RE_SLUGIFY,
)
from DefFileGenerator.cli.metadata import (  # noqa: E402
    _get_default_output as _get_default_output,
)
from DefFileGenerator.cli.metadata import (  # noqa: E402
    _guard_source_output as _guard_source_output,
)
from DefFileGenerator.cli.metadata import (  # noqa: E402
    infer_metadata_from_filename as infer_metadata_from_filename,
)
from DefFileGenerator.cli.metadata import (  # noqa: E402
    setup_logging as setup_logging,
)
from DefFileGenerator.def_gen import (  # noqa: E402
    Generator as Generator,
)
from DefFileGenerator.def_gen import (  # noqa: E402
    GeneratorConfig as GeneratorConfig,
)
from DefFileGenerator.def_gen import (  # noqa: E402
    peek_generator as peek_generator,
)
from DefFileGenerator.def_gen import (  # noqa: E402
    run_generator as run_generator,
)
from DefFileGenerator.extractor import (  # noqa: E402
    Extractor as Extractor,
)
from DefFileGenerator.extractor import (  # noqa: E402
    is_delimited_text as is_delimited_text,
)
from DefFileGenerator.io_utils import (  # noqa: E402
    OutputPaths as OutputPaths,
)
from DefFileGenerator.io_utils import (  # noqa: E402
    _atomic_replace as _atomic_replace,
)
from DefFileGenerator.io_utils import (  # noqa: E402
    iter_definition_csvs as iter_definition_csvs,
)
from DefFileGenerator.io_utils import (  # noqa: E402
    paths_refer_to_same_file as paths_refer_to_same_file,
)
from DefFileGenerator.io_utils import (  # noqa: E402
    staged_text_output as staged_text_output,
)
from DefFileGenerator.io_utils import (  # noqa: E402
    version_ledger_path as version_ledger_path,
)


def _perform_extraction(args: argparse.Namespace) -> Iterator[dict[str, Any]]:
    return _commands_convert._perform_extraction(args)


def extract_command(args: argparse.Namespace) -> None:
    _commands_convert.extract_command(args, perform_extraction_fn=_perform_extraction)


def generate_command(args: argparse.Namespace) -> None:
    _commands_convert.generate_command(args, run_generator_fn=run_generator)


def run_command(args: argparse.Namespace) -> None:
    _commands_convert.run_command(
        args,
        perform_extraction_fn=_perform_extraction,
        run_generator_fn=run_generator,
        infer_metadata_fn=infer_metadata_from_filename,
    )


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
    return _commands_convert._convert_single_doc(
        doc,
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
        perform_extraction_fn=_perform_extraction,
        run_generator_fn=run_generator,
        infer_metadata_fn=infer_metadata_from_filename,
    )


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
    return _commands_convert.batch_process_file(
        doc,
        output_dir,
        protocol,
        category_override,
        mfg_override,
        do_tag,
        strict,
        force,
        _reserved=_reserved,
        perform_extraction_fn=_perform_extraction,
        run_generator_fn=run_generator,
        infer_metadata_fn=infer_metadata_from_filename,
    )


def _batch_destinations(
    files: list[Path],
    output_dir: Path,
    manufacturer: str | None,
    report: str | Path | None,
    consolidate: bool,
) -> OutputPaths:
    return _commands_convert._batch_destinations(
        files,
        output_dir,
        manufacturer,
        report,
        consolidate,
        infer_metadata_fn=infer_metadata_from_filename,
    )


def batch_command(args: argparse.Namespace) -> None:
    _commands_convert.batch_command(
        args,
        perform_extraction_fn=_perform_extraction,
        run_generator_fn=run_generator,
        infer_metadata_fn=infer_metadata_from_filename,
    )


def _run_cli(argv: list[str] | None = None) -> None:
    _parser._run_cli(
        argv,
        handlers={
            "extract_command": extract_command,
            "validate_command": validate_command,
            "tag_command": tag_command,
            "audit_command": audit_command,
            "train_command": train_command,
            "generate_command": generate_command,
            "run_command": run_command,
            "batch_command": batch_command,
            "discover_command": discover_command,
            "report_command": report_command,
            "commit_command": commit_command,
            "history_command": history_command,
            "diff_command": diff_command,
            "restore_command": restore_command,
            "duplicates_command": duplicates_command,
            "consolidate_command": consolidate_command,
            "catalog_command": catalog_command,
            "compile_command": compile_command,
        },
    )


def main(args: list[str] | None = None) -> None:
    _parser.main(args, run_cli_fn=_run_cli)


if __name__ == "__main__":
    main()
