#!/usr/bin/env python3
"""
Convenience CLI Script: Modbus Documentation to WebdynSunPM Definition.

Extracts Modbus register maps from vendor documents (PDF, Excel, CSV, XML)
and compiles them into a WebdynSunPM definition file (.csv).
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import re
import sys
from pathlib import Path

# Ensure root package DefFileGenerator can be imported even when run directly or in debug
REPO_ROOT = Path(__file__).resolve().parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from DefFileGenerator.def_gen import GeneratorConfig, run_generator  # noqa: E402
from DefFileGenerator.extractor import Extractor, peek_generator  # noqa: E402
from DefFileGenerator.io_utils import paths_refer_to_same_file  # noqa: E402

RE_SLUGIFY = re.compile(r"[^a-zA-Z0-9]")


def _run_cli(argv: list[str] | None = None) -> None:
    if argv is None:
        argv = sys.argv[1:]
    else:
        # Strip script name if present as first element
        if argv and (
            argv[0].endswith("main.py")
            or argv[0].endswith("doc_to_webdyn.py")
            or argv[0] == "main.py"
            or argv[0] == "doc_to_webdyn.py"
        ):
            argv = argv[1:]

    parser = argparse.ArgumentParser(description="WebdynSunPM Documentation Parser")
    parser.add_argument(
        "input_file", nargs="?", help="Path to documentation (PDF, Excel, CSV, XML, JSON)"
    )
    parser.add_argument("--manufacturer", help="Manufacturer name")
    parser.add_argument("--model", help="Model name")
    parser.add_argument("--template", action="store_true", help="Generate a template definition")
    parser.add_argument("-o", "--output", help="Output filename")
    parser.add_argument("--force", action="store_true", help="Overwrite an existing output file")
    parser.add_argument("--protocol", default="Modbus")
    parser.add_argument("--category", default="Inverter")
    parser.add_argument("--sheet", help="Excel sheet name")
    parser.add_argument("--pages", help="PDF pages (comma-separated integers)")
    parser.add_argument("--mapping", help="JSON mapping file")
    parser.add_argument("--address-offset", type=int, default=0)
    parser.add_argument("--forced-write", default="")
    parser.add_argument("-v", "--verbose", action="store_true")

    args = parser.parse_args(argv)
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(levelname)s: %(message)s",
        force=True,
    )

    if args.template:
        if args.output and os.path.exists(args.output) and not args.force:
            logging.error("Output already exists. Use --force to overwrite it.")
            sys.exit(1)
        config = GeneratorConfig(output=args.output, template=True)
        if run_generator(config) is False:
            sys.exit(1)
        return

    if not args.input_file:
        logging.error("Input file is required.")
        sys.exit(1)

    if not os.path.exists(args.input_file):
        logging.error(f"Input file not found: {args.input_file}")
        sys.exit(1)

    input_file = args.input_file
    ext = os.path.splitext(input_file)[1].lower()

    mapping = {}
    if args.mapping:
        from DefFileGenerator.extractors.security import _read_document_data

        try:
            loaded = json.loads(_read_document_data(args.mapping).decode("utf-8"))
            if not isinstance(loaded, dict):
                raise ValueError("Mapping JSON must be a dictionary object.")
            mapping = loaded
        except (OSError, ValueError) as e:
            logging.error(f"Error reading mapping file: {e}")
            sys.exit(1)

    extractor = Extractor(mapping)

    pages = getattr(args, "pages", None)
    if pages and ext == ".pdf":
        from DefFileGenerator.extractors.security import MAX_PDF_PAGES

        try:
            parsed_pages: list[int] = []
            for p in pages.split(","):
                p_clean = p.strip()
                if "-" in p_clean and not p_clean.startswith("-"):
                    parts = p_clean.split("-")
                    if (
                        len(parts) == 2
                        and parts[0].strip().isdigit()
                        and parts[1].strip().isdigit()
                    ):
                        start_p, end_p = int(parts[0].strip()), int(parts[1].strip())
                        if abs(end_p - start_p) + 1 > MAX_PDF_PAGES - len(parsed_pages):
                            raise ValueError("PDF page limit exceeded")
                        step = 1 if start_p <= end_p else -1
                        parsed_pages.extend(range(start_p, end_p + step, step))
                    else:
                        raise ValueError("Invalid range")
                else:
                    if len(parsed_pages) >= MAX_PDF_PAGES:
                        raise ValueError("PDF page limit exceeded")
                    parsed_pages.append(int(p_clean))
            pages = parsed_pages
        except ValueError:
            logging.error("Invalid format for --pages. Expected comma-separated integers.")
            sys.exit(1)

    sheet_arg = getattr(args, "sheet", None)
    if ext in [".xlsx", ".xlsm", ".xltx", ".xltm", ".xls"]:
        raw = extractor.extract_from_excel(args.input_file, sheet_arg)
    elif ext == ".pdf":
        raw = extractor.extract_from_pdf(args.input_file, pages)  # pyright: ignore[reportArgumentType]
    elif ext in {".csv", ".tsv", ".txt"}:
        raw = extractor.extract_from_csv(args.input_file)
    elif ext == ".xml":
        raw = extractor.extract_from_xml(args.input_file)
    elif ext == ".json":
        raw = extractor.extract_from_json(args.input_file)
    else:
        logging.error(f"Unsupported extension: {ext}")
        sys.exit(1)

    has_data, raw_peeked = peek_generator(raw)
    if not has_data:
        logging.error("No data extracted.")
        sys.exit(1)

    mapped = extractor.map_and_clean(raw_peeked, args.address_offset)
    has_regs, mapped_peeked = peek_generator(mapped)
    if not has_regs:
        logging.error("No registers extracted.")
        sys.exit(1)

    m_name = args.manufacturer or "Manufacturer"
    m_model = args.model or "Model"
    output_file = args.output
    if not output_file:
        output_file = f"{RE_SLUGIFY.sub('_', m_name).lower()}_{RE_SLUGIFY.sub('_', m_model).lower()}_definition.csv"

    if paths_refer_to_same_file(args.input_file, output_file):
        logging.error("The output file must be different from the input document.")
        sys.exit(1)
    if os.path.exists(output_file) and not args.force:
        logging.error("Output already exists. Use --force to overwrite it.")
        sys.exit(1)

    config = GeneratorConfig(
        input_file=args.input_file,
        output=output_file,
        manufacturer=m_name,
        model=m_model,
        protocol=args.protocol,
        category=args.category,
        forced_write=args.forced_write,
        address_offset=0,
        strict_validation=True,
    )
    if run_generator(config, input_data=mapped_peeked) is False:
        logging.error("Definition generation failed.")
        sys.exit(1)


def main(args: list[str] | None = None) -> None:
    try:
        _run_cli(args)
    except KeyboardInterrupt:
        sys.exit(130)
    except SystemExit as e:
        sys.exit(e.code)
    except Exception as e:
        logging.error(f"An unexpected error occurred: {e}")
        import traceback

        logging.debug(traceback.format_exc())
        sys.exit(1)


if __name__ == "__main__":
    main()
