"""Atomic CSV writer, template generator, and top-level run_generator orchestration."""

from __future__ import annotations

import codecs
import csv
import logging
import os
import sys
import tempfile
from collections.abc import Callable, Iterable
from contextlib import nullcontext, suppress
from typing import Any

from .models import MAX_DOCUMENT_INPUT_BYTES, CSVHeaderConfig, GeneratorConfig
from .sanitization import normalize_protocol, sanitize_csv_field, sanitize_unit


def _resolve_header_metadata(
    config: CSVHeaderConfig | GeneratorConfig | str | None,
    args: tuple[Any, ...],
    kwargs: dict[str, Any],
) -> tuple[str, str, str, str, str, str]:
    if isinstance(config, (CSVHeaderConfig, GeneratorConfig)):
        mfg_val = getattr(config, "manufacturer", "") or ""
        model_val = getattr(config, "model", "") or ""
        protocol_val = getattr(config, "protocol", "Modbus") or "Modbus"
        category_val = getattr(config, "category", "Inverter") or "Inverter"
        forced_write_val = getattr(config, "forced_write", "") or ""
    elif isinstance(config, str):
        mfg_val = config
        model_val = str(args[0]) if args else str(kwargs.get("model", ""))
        protocol_val = (
            str(args[1]) if len(args) > 1 else str(kwargs.get("protocol", "Modbus"))
        ) or "Modbus"
        category_val = (
            str(args[2]) if len(args) > 2 else str(kwargs.get("category", "Inverter"))
        ) or "Inverter"
        forced_write_val = (
            str(args[3]) if len(args) > 3 else str(kwargs.get("forced_write", ""))
        ) or ""
    else:
        mfg_val = str(kwargs.get("manufacturer", "")) or ""
        model_val = str(kwargs.get("model", "")) or ""
        protocol_val = str(kwargs.get("protocol", "Modbus")) or "Modbus"
        category_val = str(kwargs.get("category", "Inverter")) or "Inverter"
        forced_write_val = str(kwargs.get("forced_write", "")) or ""

    protocol_val = normalize_protocol(protocol_val)
    encoding_val = (
        getattr(config, "encoding", "utf-8")
        if isinstance(config, (CSVHeaderConfig, GeneratorConfig))
        else str(kwargs.get("encoding", "utf-8"))
    ) or "utf-8"
    return mfg_val, model_val, protocol_val, category_val, forced_write_val, encoding_val


def write_output_csv(
    output: str | os.PathLike[str] | Any | None,
    processed_rows: Iterable[dict[str, Any]],
    config: CSVHeaderConfig | GeneratorConfig | str | None = None,
    *args: Any,
    validation_strict: bool | None = None,
    atomic_replace_fn: Callable[[str, str], None] | None = None,
    validate_fn: Callable[[str, bool], bool] | None = None,
    tempfile_mod: Any = tempfile,
    **kwargs: Any,
) -> bool:
    """Write WebdynSunPM definition CSV output atomically with DDE sanitization."""
    mfg_val, model_val, protocol_val, category_val, forced_write_val, encoding_val = (
        _resolve_header_metadata(config, args, kwargs)
    )
    if atomic_replace_fn is None:
        from DefFileGenerator.io_utils import _atomic_replace as default_replace

        atomic_replace_fn = default_replace

    type_counts = {"1": 0, "2": 0, "3": 0, "4": 0}
    type_labels = {"1": "Coils", "2": "Discrete", "3": "Holding", "4": "Input"}
    is_path_output = isinstance(output, (str, os.PathLike))
    if isinstance(output, str):
        output_path_str: str | None = output
    elif isinstance(output, os.PathLike):
        output_path_str = os.fsdecode(os.fspath(output))
    else:
        output_path_str = None

    outfile: Any = None
    temp_path: str | None = None
    stream_staging = not is_path_output and validation_strict is not None
    owns_output = is_path_output or stream_staging
    target_stream: Any = sys.stdout if output is None else output

    try:
        if is_path_output:
            assert output_path_str is not None
            target_path = os.path.abspath(output_path_str)
            target_dir = os.path.dirname(target_path)
            fd, temp_path = tempfile_mod.mkstemp(
                prefix=f".{os.path.basename(target_path)}.",
                suffix=".tmp",
                dir=target_dir or None,
            )
            outfile = os.fdopen(fd, "w", newline="", encoding=encoding_val)
        elif stream_staging:
            outfile = tempfile_mod.NamedTemporaryFile(
                mode="w", newline="", encoding=encoding_val, delete=False
            )
            temp_path = outfile.name
        elif output is None:
            outfile = sys.stdout
        else:
            outfile = output

        csv_mod = getattr(sys.modules.get("DefFileGenerator.def_gen"), "csv", csv)
        writer = csv_mod.writer(outfile, delimiter=";", lineterminator="\r\n")
        writer.writerow(
            [
                sanitize_csv_field(protocol_val),
                sanitize_csv_field(category_val),
                sanitize_csv_field(mfg_val),
                sanitize_csv_field(model_val),
                sanitize_csv_field(forced_write_val),
                "",
                "",
                "",
                "",
                "",
                "",
            ]
        )

        total = 0
        for index, row in enumerate(processed_rows, start=1):
            writer.writerow(
                [
                    str(index),
                    sanitize_csv_field(row["Info1"]),
                    sanitize_csv_field(row["Info2"]),
                    sanitize_csv_field(row["Info3"]),
                    sanitize_csv_field(row["Info4"]),
                    sanitize_csv_field(row["Name"]),
                    sanitize_csv_field(row["Tag"]),
                    sanitize_csv_field(row["CoefA"]),
                    sanitize_csv_field(row["CoefB"]),
                    sanitize_unit(row["Unit"]),
                    sanitize_csv_field(row["Action"]),
                ]
            )
            info1_key = str(row["Info1"])
            type_counts[info1_key] = type_counts.get(info1_key, 0) + 1
            total += 1

        if owns_output:
            if validation_strict is not None and total == 0:
                logging.error("No valid registers generated; destination preserved.")
                return False
            outfile.flush()
            os.fsync(outfile.fileno())
            outfile.close()
            outfile = None
            if temp_path is not None:
                if validation_strict is not None and validate_fn is not None:
                    if not validate_fn(temp_path, validation_strict):
                        logging.error("Output definition failed validation; destination preserved.")
                        return False
                if is_path_output:
                    assert output_path_str is not None
                    atomic_replace_fn(temp_path, os.path.abspath(output_path_str))
                    temp_path = None
                    from DefFileGenerator.versioning import sync_versioning_for_output

                    sync_versioning_for_output(output_path_str)
                else:
                    with open(temp_path, encoding=encoding_val, newline="") as staged:
                        while chunk := staged.read(65536):
                            if target_stream.write(chunk) != len(chunk):
                                raise OSError("Incomplete definition stream write")

        summary = ", ".join(
            [f"{type_labels.get(str(k), str(k))}: {v}" for k, v in type_counts.items() if v > 0]
        )
        if summary:
            logging.info(f"Generated {total} registers ({summary})")
        return True
    except Exception as e:
        if not stream_staging and not isinstance(e, (OSError, csv.Error)):
            raise
        logging.error(f"Error writing output CSV: {e}")
        return False
    finally:
        if owns_output and outfile is not None:
            with suppress(OSError):
                outfile.close()
        if temp_path is not None:
            with suppress(OSError):
                os.unlink(temp_path)


def generate_template(
    output_file: str | None,
    mode: str = "input",
    *,
    staged_text_output_fn: Callable[..., Any] | None = None,
) -> bool:
    """Generate a sample input or definition CSV template."""
    if staged_text_output_fn is None:
        from DefFileGenerator.io_utils import staged_text_output as default_staged

        staged_text_output_fn = default_staged

    if mode == "definition":
        headers = [
            "Modbus",
            "Inverter",
            "SampleManufacturer",
            "SampleModel",
            "",
            "",
            "",
            "",
            "",
            "",
            "",
        ]
        rows = [
            [
                "1",
                "3",
                "40001",
                "U16",
                "",
                "Active Power",
                "active_power",
                "1.000000",
                "0.000000",
                "W",
                "4",
            ],
            [
                "2",
                "3",
                "40002",
                "U16",
                "",
                "Voltage",
                "voltage",
                "0.100000",
                "0.000000",
                "V",
                "4",
            ],
        ]
        delimiter = ";"
    else:
        headers = [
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
        rows = [
            [
                "Example Variable",
                "example_tag",
                "Holding Register",
                "30001",
                "U16",
                "1",
                "0",
                "V",
                "4",
                "0",
            ],
            [
                "Convenience String",
                "str_tag",
                "Holding Register",
                "30030",
                "STR20",
                "",
                "",
                "",
                "4",
                "",
            ],
        ]
        delimiter = ","

    try:
        if output_file:
            parent = os.path.dirname(os.path.abspath(output_file))
            if not os.path.isdir(parent):
                raise NotADirectoryError(f"Template output directory unavailable: {parent}")
        output_context = (
            staged_text_output_fn(output_file, encoding="utf-8")
            if output_file
            else nullcontext(sys.stdout)
        )
        with output_context as outfile:
            writer = csv.writer(outfile, delimiter=delimiter, lineterminator="\r\n")
            writer.writerow(headers)
            writer.writerows(rows)
        return True
    except (OSError, csv.Error) as e:
        logging.error(f"Error generating template: {e}")
        return False


def _detect_input_csv_encoding(input_file: str) -> str | None:
    if os.path.getsize(input_file) > MAX_DOCUMENT_INPUT_BYTES:
        logging.error(f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes.")
        return None
    encoding = "utf-8-sig"
    total_bytes = 0
    with open(input_file, mode="rb") as f:
        first_chunk = f.read(65536)
        total_bytes += len(first_chunk)
        if total_bytes > MAX_DOCUMENT_INPUT_BYTES:
            logging.error(f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes.")
            return None
        if first_chunk.startswith((b"\xff\xfe", b"\xfe\xff")):
            encoding = "utf-16"
            chunk = first_chunk
            while chunk:
                chunk = f.read(65536)
                total_bytes += len(chunk)
                if total_bytes > MAX_DOCUMENT_INPUT_BYTES:
                    logging.error(
                        f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes."
                    )
                    return None
        else:
            if b"\x00" in first_chunk:
                logging.error("Input CSV contains prohibited NUL bytes.")
                return None
            decoder = codecs.getincrementaldecoder("utf-8-sig")(errors="strict")
            try:
                chunk = first_chunk
                while chunk:
                    decoder.decode(chunk, final=False)
                    chunk = f.read(65536)
                    total_bytes += len(chunk)
                    if total_bytes > MAX_DOCUMENT_INPUT_BYTES:
                        logging.error(
                            f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes."
                        )
                        return None
                    if b"\x00" in chunk:
                        logging.error("Input CSV contains prohibited NUL bytes.")
                        return None
                decoder.decode(b"", final=True)
            except UnicodeDecodeError:
                encoding = "windows-1252"
                while chunk := f.read(65536):
                    total_bytes += len(chunk)
                    if total_bytes > MAX_DOCUMENT_INPUT_BYTES:
                        logging.error(
                            f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes."
                        )
                        return None
                    if b"\x00" in chunk:
                        logging.error("Input CSV contains prohibited NUL bytes.")
                        return None
    return encoding


def run_generator(
    config: GeneratorConfig,
    input_data: Iterable[dict[str, Any]] | None = None,
    *,
    generator_cls: type[Any],
    generate_template_fn: Callable[[str | None, str], bool],
    version_ledger_path_fn: Callable[[str], Any] | None = None,
    paths_refer_to_same_file_fn: Callable[[str, str], bool] | None = None,
) -> bool:
    """Execute definition generation from GeneratorConfig and optional input stream."""
    if version_ledger_path_fn is None or paths_refer_to_same_file_fn is None:
        from DefFileGenerator.io_utils import (
            paths_refer_to_same_file as default_same,
        )
        from DefFileGenerator.io_utils import (
            version_ledger_path as default_ledger,
        )

        version_ledger_path_fn = version_ledger_path_fn or default_ledger
        paths_refer_to_same_file_fn = paths_refer_to_same_file_fn or default_same

    if config.input_file and config.output:
        ledger = version_ledger_path_fn(config.output)
        if paths_refer_to_same_file_fn(config.input_file, config.output) or (
            ledger is not None and paths_refer_to_same_file_fn(config.input_file, str(ledger))
        ):
            logging.error("The output file and version ledger must differ from the source file.")
            return False

    generator = generator_cls(
        strict=config.strict_validation is True, diagnostics=config.diagnostics
    )
    if type(config.address_offset) is not int or abs(config.address_offset) > 65535:
        if config.diagnostics is not None:
            config.diagnostics.append(
                dict(
                    line=0,
                    code="INVALID_OFFSET",
                    field="Address",
                    message="Expected an integer in -65535..65535",
                )
            )
        logging.error("Invalid address offset")
        return False
    if config.template:
        mode = config.template_mode
        if input_data is not None:
            mode = "definition"
        return generate_template_fn(config.output, mode)

    manufacturer = config.manufacturer or "Manufacturer"
    model = config.model or "Model"

    if input_data is None:
        if not config.input_file:
            logging.error("input_file or input_data is required.")
            return False
        if not os.path.exists(config.input_file):
            logging.error(f"Input file not found: {config.input_file}")
            return False

    try:
        hdr_cfg = CSVHeaderConfig(
            manufacturer=manufacturer,
            model=model,
            protocol=config.protocol,
            category=config.category,
            encoding=config.encoding,
            forced_write=config.forced_write,
        )
        if input_data is not None:
            processed_rows = generator.process_rows(
                input_data,
                config.address_offset,
                address_convention=config.address_convention,
                byte_order=config.byte_order,
                sort_registers=config.sort_registers,
                deduplicate_policy=config.deduplicate_policy,
                canonicalize_units=config.canonicalize_units,
                extract_units_from_name=config.extract_units_from_name,
            )
            return bool(
                generator.write_output_csv(
                    config.output,
                    processed_rows,
                    hdr_cfg,
                    validation_strict=generator.strict,
                )
            )

        assert config.input_file is not None
        encoding = _detect_input_csv_encoding(config.input_file)
        if encoding is None:
            return False

        with open(config.input_file, encoding=encoding, newline="") as csvfile:
            snippet = csvfile.read(2048)
            csvfile.seek(0)
            try:
                dialect = csv.Sniffer().sniff(snippet, delimiters=";,")
            except csv.Error:
                dialect = csv.excel
            reader = csv.DictReader(csvfile, dialect=dialect)
            processed_rows = generator.process_rows(
                reader,
                config.address_offset,
                address_convention=config.address_convention,
                byte_order=config.byte_order,
                sort_registers=config.sort_registers,
                deduplicate_policy=config.deduplicate_policy,
                canonicalize_units=config.canonicalize_units,
                extract_units_from_name=config.extract_units_from_name,
            )
            return bool(
                generator.write_output_csv(
                    config.output,
                    processed_rows,
                    hdr_cfg,
                    validation_strict=generator.strict,
                )
            )
    except Exception as e:
        logging.error(f"An error occurred during generation: {e}")
        return False
