#!/usr/bin/env python3
"""CSV, XML, and JSON register extraction."""

from __future__ import annotations

import csv
import io
import json
import logging
import math
import os
import re
from collections.abc import Callable, Iterator
from typing import Any

from DefFileGenerator.core.protocol_intel import parse_scaling_expression
from DefFileGenerator.def_gen import Generator

from .columns import _JSON_FIELDS
from .security import (
    ET,
    HAS_DEFUSEDXML,
    SECURITY_EXCEPTIONS,
    XML_PARSE_ERRORS,
    ExtractionError,
    _read_document_data,
)


def _json_float(token: str) -> float:
    # Preserve the distinction between an explicit zero and numeric underflow.
    number = float(token)
    if not math.isfinite(number) or (
        number == 0 and re.search(r"[1-9]", token.lower().partition("e")[0])
    ):
        raise ExtractionError("JSON numeric value outside the supported range.")
    return number


def _unique_json_fields(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    result = dict(pairs)
    if len(result) != len(pairs):
        raise ExtractionError("Duplicate JSON field.")
    return result


def _json_register(item: Any, fc: str | None) -> dict[str, Any]:
    """Resolve aliases per register, keeping source keys available for custom mappings."""
    if not isinstance(item, dict):
        raise ExtractionError("Expected a JSON register object.")
    canonical: dict[str, Any] = {}
    for key, value in item.items():
        if not isinstance(key, str):
            raise ExtractionError(f"Expected string register field key, got {type(key).__name__}.")
        field = _JSON_FIELDS.get(key.strip().casefold())
        if not field:
            continue
        if field in canonical and (
            type(canonical[field]) is not type(value) or canonical[field] != value
        ):
            raise ExtractionError(f"Conflicting JSON fields for {field}.")
        if isinstance(value, (bool, list, dict)) or (
            isinstance(value, float) and not math.isfinite(value)
        ):
            raise ExtractionError(f"Invalid JSON register value for {field}.")
        if field in {"Factor", "Gain", "Offset", "ScaleFactor"} and value not in (None, ""):
            if not math.isfinite(Generator._parse_numeric(value, default=math.nan)):
                if (
                    field in {"Factor", "Gain", "ScaleFactor"}
                    and parse_scaling_expression(str(value)) is not None
                ):
                    pass
                else:
                    raise ExtractionError(f"Invalid JSON numeric value for {field}.")
        canonical[field] = value
    if fc is not None:
        supplied = canonical.get("RegisterType")
        if supplied not in (None, ""):
            try:
                actual = Generator(strict=True)._determine_info1(str(supplied), 1)
            except ValueError as exc:
                raise ExtractionError("Invalid JSON function code") from exc
            if actual != fc:
                raise ExtractionError("JSON function code conflicts with register bank")
        canonical["RegisterType"] = fc
    return {**canonical, **{key: value for key, value in item.items() if key not in canonical}}


def extract_from_csv(
    filepath: str,
    *,
    csv_mod: Any = None,
    report_fn: Callable[[int, str, str, str], None] | None = None,
) -> Iterator[Iterator[dict[str, Any]]]:
    """
    Extracts register tables from delimited CSV or TSV files.

    Auto-detects UTF-16, UTF-8-sig, or CP1252 character encodings and sniffs delimiters.
    Directly identifies already-formatted WebdynSunPM definition files.

    Args:
        filepath: Path to the CSV file.

    Yields:
        Iterator[dict[str, Any]]: Generator yielding dictionary rows.
    """
    csv_backend = csv if csv_mod is None else csv_mod

    def _report(lno: int, code: str, field: str, message: str) -> None:
        if report_fn is not None:
            report_fn(lno, code, field, message)

    def csv_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
        def csv_table_generator() -> Iterator[dict[str, Any]]:
            try:
                raw_bytes = _read_document_data(filepath)

                if raw_bytes.startswith((b"\xff\xfe", b"\xfe\xff")):
                    encoding = "utf-16"
                elif raw_bytes.startswith(b"\xef\xbb\xbf"):
                    encoding = "utf-8-sig"
                else:
                    try:
                        raw_bytes.decode("utf-8")
                        encoding = "utf-8-sig"
                    except UnicodeDecodeError:
                        encoding = "cp1252"

                # Never replace undecodable bytes in a register name or value.
                text = raw_bytes.decode(encoding)
                if "\x00" in text:
                    raise csv_backend.Error("NUL characters are not valid in register CSV input.")
                if not text:
                    return

                f_io = io.StringIO(text, newline="")
                first_line = f_io.readline(4096)
                f_io.seek(0)
                first_parts = first_line.split(";")
                first_cell = first_parts[0].strip().strip('"')
                is_webdyn_header = (
                    first_cell
                    and ";" in first_line
                    and Generator.normalize_protocol(first_cell) == "Modbus"
                    and (
                        len(first_parts) == 11
                        or (
                            first_cell.lower() in {"modbusrtu", "modbustcp"}
                            and not any(p.strip() for p in first_parts[5:])
                        )
                    )
                )
                if is_webdyn_header:
                    webdyn_headers = [
                        "Index",
                        "RegisterType",
                        "Address",
                        "Type",
                        "Info4",
                        "Name",
                        "Tag",
                        "Factor",
                        "Offset",
                        "Unit",
                        "Action",
                    ]
                    reader = csv_backend.reader(f_io, delimiter=";", strict=True)
                    if len(next(reader)) != len(webdyn_headers):
                        raise csv_backend.Error("Webdyn header must contain 11 fields.")
                    for row in reader:
                        if not any(cell.strip() for cell in row):
                            continue
                        if len(row) != len(webdyn_headers):
                            raise csv_backend.Error(
                                f"Webdyn row {reader.line_num} must contain 11 fields."
                            )
                        yield dict(zip(webdyn_headers, [c.strip() for c in row], strict=True))
                    return

                snippet = text[:2048]
                try:
                    dialect = csv_backend.Sniffer().sniff(snippet, delimiters=";,\t")
                    delimiter = dialect.delimiter
                except csv_backend.Error:
                    delimiter = ","
                    for d in (";", ",", "\t"):
                        if d in snippet:
                            delimiter = d
                            break

                dict_reader = csv_backend.DictReader(f_io, delimiter=delimiter, strict=True)
                fields = [k.strip().casefold() for k in (dict_reader.fieldnames or []) if k.strip()]
                if len(fields) != len(set(fields)):
                    seen_headers: set[str] = set()
                    headers = list(dict_reader.fieldnames or [])
                    for index, header in enumerate(headers):
                        key = header.strip().casefold()
                        if key and key in seen_headers:
                            if key != "description":
                                raise csv_backend.Error(
                                    "Duplicate CSV header fields are ambiguous."
                                )
                            # Keep the first label and preserve secondary descriptions separately.
                            alias = f"Description ({index + 1})"
                            if alias.casefold() in fields:
                                raise csv_backend.Error("Duplicate description alias.")
                            headers[index] = alias
                            _report(
                                1,
                                "DUPLICATE_DESCRIPTION",
                                "Description",
                                f"Retained column {index + 1} as {alias}",
                            )
                        seen_headers.add(key)
                    dict_reader.fieldnames = headers
                for d_row in dict_reader:
                    row_has_data = any(
                        (v.strip() if isinstance(v, str) else any(str(x).strip() for x in v))
                        for k, v in d_row.items()
                        if k is not None and v is not None
                    )
                    if row_has_data:
                        if any(k and k.strip() and v is None for k, v in d_row.items()):
                            raise csv_backend.Error(
                                f"Missing field in CSV record ending on line {dict_reader.line_num}."
                            )
                        yield {str(k): v for k, v in d_row.items() if k is not None}
            except OSError as e:
                logging.error(f"File IO Error extracting from CSV {filepath}: {e}")
            except csv_backend.Error as e:
                logging.error(f"CSV Parsing Error in {filepath}: {e}")
                raise ExtractionError(f"CSV parsing failed in {filepath}: {e}") from e
            except UnicodeError as e:
                logging.error(f"Encoding Error extracting from CSV {filepath}: {e}")
                raise ExtractionError(f"CSV decoding failed in {filepath}: {e}") from e
            except (ValueError, TypeError, AttributeError) as e:
                logging.error(f"Unexpected error extracting from CSV {filepath}: {e}")
                raise ExtractionError(f"CSV extraction failed in {filepath}: {e}") from e

        yield csv_table_generator()

    return csv_tables_generator()


def extract_from_xml(
    filepath: str,
    *,
    has_defusedxml: bool | None = None,
    et_mod: Any = None,
) -> Iterator[Iterator[dict[str, Any]]]:
    """
    Extracts register tables from XML documentation using defusedxml.

    Safely parses XML documents without entity expansion or external resource fetching.

    Args:
        filepath: Path to the XML file.

    Yields:
        Iterator[dict[str, Any]]: Generator yielding dictionary rows.
    """
    use_defusedxml = HAS_DEFUSEDXML if has_defusedxml is None else has_defusedxml
    et_backend = ET if et_mod is None else et_mod
    if not use_defusedxml or et_backend is None:
        logging.error("defusedxml is required for secure XML parsing.")
        return iter([])

    def xml_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
        if not os.path.exists(filepath):

            def missing_xml_gen() -> Iterator[dict[str, Any]]:
                logging.error(f"XML file not found: {filepath}")
                yield from ()

            yield missing_xml_gen()
            return

        def xml_generator() -> Iterator[dict[str, Any]]:
            try:
                tree = et_backend.parse(io.BytesIO(_read_document_data(filepath)), forbid_dtd=True)
                root = tree.getroot()

                seen = set()
                for elem in root.iter():
                    row = {}
                    fields: dict[str, str] = {}
                    for child in elem:
                        if len(child) == 0 and child.text:
                            value = child.text.strip()
                            local_tag = child.tag.rsplit("}", 1)[-1]
                            key = local_tag.casefold()
                            field = _JSON_FIELDS.get(key)
                            if field and fields.setdefault(field, value) != value:
                                raise ExtractionError(f"Conflicting XML fields for {field}.")
                            row[local_tag] = value
                    if len(row) >= 2:
                        js = json.dumps(row, sort_keys=True)
                        if js not in seen:
                            seen.add(js)
                            yield row
            except SECURITY_EXCEPTIONS as e:
                logging.error(f"Security error parsing XML {filepath}: {e}")
                raise
            except XML_PARSE_ERRORS + (OSError,) as e:
                logging.error(f"File IO Error or Parsing Error extracting from XML {filepath}: {e}")
            except (ValueError, TypeError) as e:
                logging.error(f"Error extracting from XML {filepath}: {e}")

        yield xml_generator()

    return xml_tables_generator()


def extract_from_json(filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
    """
    Extracts register tables from Modbus device JSON specification files.

    Supports standard schemas with 'holding_registers', 'input_registers',
    'coils', 'discrete_inputs', or flat 'registers' lists.

    Args:
        filepath: Path to the JSON file.

    Yields:
        Iterator[dict[str, Any]]: Generator yielding dictionary rows.
    """

    def json_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
        if not os.path.exists(filepath):

            def missing_json_gen() -> Iterator[dict[str, Any]]:
                logging.error(f"JSON file not found: {filepath}")
                yield from ()

            yield missing_json_gen()
            return

        def json_generator() -> Iterator[dict[str, Any]]:
            try:
                data = json.loads(
                    _read_document_data(filepath).decode("utf-8-sig"),
                    object_pairs_hook=_unique_json_fields,
                    parse_float=_json_float,
                )

                section_map = [
                    ("holding_registers", "3"),
                    ("input_registers", "4"),
                    ("coils", "1"),
                    ("discrete_inputs", "2"),
                ]
                if isinstance(data, dict):
                    from .yaml_sunspec import extract_sunspec_model_dict, is_sunspec_model_payload

                    if is_sunspec_model_payload(data):
                        for item in extract_sunspec_model_dict(data):
                            yield item
                        return
                    if data.get("registers") and any(data.get(k) for k, _ in section_map):
                        raise ExtractionError("Cannot mix flat registers and named banks")
                    found_section = False
                    for section_key, fc_code in section_map:
                        regs = data.get(section_key, [])
                        if not isinstance(regs, list):
                            raise ExtractionError(f"Expected a list in JSON field {section_key}.")
                        if regs:
                            found_section = True
                            for item in regs:
                                yield _json_register(item, fc_code)
                    if found_section:
                        return
                    data = data.get("registers", [])
                if not isinstance(data, list):
                    raise ExtractionError("Expected a JSON register list.")
                for item in data:
                    yield _json_register(item, None)
            except OSError as e:
                logging.error(f"File IO Error extracting from JSON {filepath}: {e}")
                raise ExtractionError(f"JSON reading failed in {filepath}: {e}") from e
            except (ValueError, RecursionError) as e:
                logging.error(f"JSON Parsing Error in {filepath}: {e}")
                raise ExtractionError(f"JSON parsing failed in {filepath}: {e}") from e

        yield json_generator()

    return json_tables_generator()
