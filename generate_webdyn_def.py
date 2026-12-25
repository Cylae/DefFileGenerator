#!/usr/bin/env python3
"""
Robust programmatic execution script to generate and validate WebdynSunPM definition files (.csv)
using the DefFileGenerator package.
"""

import logging
import os
import sys
from pathlib import Path

# Ensure root package DefFileGenerator can be imported even when run directly or in debug
REPO_ROOT = Path(__file__).resolve().parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from DefFileGenerator.def_gen import (  # noqa: E402
    Generator,
    GeneratorConfig,
    WebdynDefConfig,
    run_generator,
)
from DefFileGenerator.extractor import Extractor, peek_generator  # noqa: E402
from DefFileGenerator.io_utils import paths_refer_to_same_file  # noqa: E402


def setup_logging() -> None:
    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s", force=True)


def generate_webdyn_definition(
    input_file: str | WebdynDefConfig,
    output_file: str | None = None,
    manufacturer: str | None = None,
    model: str | None = None,
    protocol: str = "Modbus",
    category: str = "Inverter",
    address_offset: int = 0,
    strict_validation: bool = True,
    report_file: str | None = None,
) -> bool:
    """
    Extracts registers from a manufacturer documentation file (PDF, Excel, CSV, or XML)
    and generates a validated WebdynSunPM definition CSV file.

    Args:
        input_file: Path or WebdynDefConfig object
        output_file: Path to save the generated WebdynSunPM definition CSV
        manufacturer: Manufacturer name (e.g., "Huawei")
        model: Model name (e.g., "SUN2000")
        protocol: Protocol string (default "Modbus")
        category: Category string (default "Inverter")
        address_offset: Value to shift all register addresses by (default 0)
        strict_validation: Whether to fail on warnings like address overlaps (default True)
        report_file: Optional path to save a detailed Markdown technical report

    Returns:
        bool: True if generation and validation succeeded, False otherwise
    """
    if isinstance(input_file, WebdynDefConfig):
        cfg = input_file
        input_file = cfg.input_file
        output_file = cfg.output_file
        manufacturer = cfg.manufacturer
        model = cfg.model
        protocol = cfg.protocol
        category = cfg.category
        address_offset = cfg.address_offset
        strict_validation = cfg.strict_validation
    elif output_file is None or manufacturer is None or model is None:
        logging.error(
            "output_file, manufacturer, and model parameters are required when not using WebdynDefConfig."
        )
        return False

    if not os.path.exists(input_file):
        logging.error(f"Input file not found: {input_file}")
        return False

    if output_file and paths_refer_to_same_file(input_file, output_file):
        logging.error("The output file must be different from the input document.")
        return False

    ext = os.path.splitext(input_file)[1].lower()
    extractor = Extractor()

    logging.info(f"Step 1: Extracting raw register data from: {input_file}")
    try:
        if ext in [".xlsx", ".xls", ".xlsm", ".xltx", ".xltm"]:
            raw_data = extractor.extract_from_excel(input_file)
        elif ext == ".pdf":
            raw_data = extractor.extract_from_pdf(input_file)
        elif ext in [".csv", ".tsv", ".txt"]:
            raw_data = extractor.extract_from_csv(input_file)
        elif ext == ".xml":
            raw_data = extractor.extract_from_xml(input_file)
        elif ext == ".json":
            raw_data = extractor.extract_from_json(input_file)
        else:
            logging.error(f"Unsupported file format: {ext}")
            return False
        # Extraction and mapping are lazy: parser errors can occur while peeking,
        # rather than when constructing the iterator.
        has_data, raw_data_peeked = peek_generator(raw_data)
        if not has_data:
            logging.error("No register data could be extracted from the file.")
            return False

        logging.info("Step 2: Cleaning and mapping fields (addresses, types, tags)...")
        mapped_gen = extractor.map_and_clean(raw_data_peeked, address_offset)
        has_regs, mapped_peeked = peek_generator(mapped_gen)
        if not has_regs:
            logging.error("No valid registers mapped after cleaning step.")
            return False
    except Exception as e:
        logging.error(f"Failed to extract registers due to error: {e}")
        return False

    logging.info(f"Step 3: Writing WebdynSunPM definition file to: {output_file}")
    config = GeneratorConfig(
        input_file=input_file,
        output=output_file,
        manufacturer=manufacturer,
        model=model,
        protocol=protocol,
        category=category,
        address_offset=0,  # Already applied during extraction mapping
        strict_validation=strict_validation,
    )

    try:
        if run_generator(config, input_data=mapped_peeked) is False:
            logging.error("Definition generation failed; the destination was not replaced.")
            return False
    except Exception as e:
        logging.error(f"Error during WebdynSunPM file generation: {e}")
        return False

    logging.info("Step 4: Validating the generated definition file...")
    generator = Generator()
    is_valid = generator.validate_csv(output_file, strict=strict_validation)

    if is_valid:
        logging.info(
            f"Success! Definition file successfully generated and validated at '{output_file}'"
        )
        if report_file and output_file:
            from DefFileGenerator.report_generator import generate_single_definition_report

            generate_single_definition_report(output_file, output_report_path=report_file)
            logging.info(f"Technical report generated at '{report_file}'")
        return True
    else:
        logging.error("Validation failed! The generated file contains critical errors or overlaps.")
        return False


def main() -> None:
    setup_logging()

    raw_args = sys.argv[1:]
    usage_line = (
        "  python3 generate_webdyn_def.py <input_file> <output_file> "
        "<manufacturer> <model> [protocol] [category] [--report <path>]"
    )

    if any(arg in ("-h", "--help") for arg in raw_args):
        print("Usage:")
        print(usage_line)
        sys.exit(0)
        return

    # Extract named flags before positional parsing so they never corrupt optional args
    report_file = None
    flag_values: dict[str, str] = {}
    supported_value_flags = {
        "--report": "report",
        "--manufacturer": "manufacturer",
        "--model": "model",
        "--protocol": "protocol",
        "--category": "category",
    }
    positional: list[str] = []
    idx = 0
    while idx < len(raw_args):
        arg = raw_args[idx]
        if arg in supported_value_flags:
            if idx + 1 >= len(raw_args) or raw_args[idx + 1].startswith("--"):
                logging.error(f"{arg} requires a value.")
                sys.exit(2)
                return
            flag_values[supported_value_flags[arg]] = raw_args[idx + 1]
            idx += 2
            continue
        if arg.startswith("--"):
            logging.error(f"Unknown option: {arg}")
            print("Usage:")
            print(usage_line)
            sys.exit(2)
            return
        positional.append(arg)
        idx += 1

    report_file = flag_values.get("report")

    # Preserve legacy zero-argument demo mode while rejecting incomplete positional invocations
    if len(positional) == 0 and not flag_values:
        print("Usage:")
        print(usage_line)
        print("\nDemo execution using sample registers:")

        sample_in = "sample_register_map.csv"
        sample_out = "sample_output_definition.csv"

        # Create a sample register CSV if not present, to run the demo
        if not os.path.exists(sample_in):
            from DefFileGenerator.io_utils import staged_text_output

            with staged_text_output(sample_in, encoding="utf-8") as f:
                f.write("Register,Name,Data Type,Unit,Scale,Access\n")
                f.write("40001,AC Power,uint16,W,1,R\n")
                f.write("40002,DC Voltage,uint16,V,0.1,R\n")
                f.write("40003,Temperature,int16,degC,0.1,R\n")

        logging.info("Running demo generation...")
        success = generate_webdyn_definition(
            input_file=sample_in,
            output_file=sample_out,
            manufacturer="DemoMfg",
            model="DemoModel",
            report_file=report_file or "sample_technical_report.md",
        )
        sys.exit(0 if success else 1)
        return

    if len(positional) < 2:
        logging.error(
            "Missing required arguments: <input_file> <output_file> <manufacturer> <model>"
        )
        print("Usage:")
        print(usage_line)
        sys.exit(2)
        return

    input_file = positional[0]
    output_file = positional[1]
    remaining = list(positional[2:])
    manufacturer = flag_values.get("manufacturer") or (remaining.pop(0) if remaining else None)
    model = flag_values.get("model") or (remaining.pop(0) if remaining else None)
    if not manufacturer or not model:
        logging.error(
            "Missing required arguments: <input_file> <output_file> <manufacturer> <model>"
        )
        print("Usage:")
        print(usage_line)
        sys.exit(2)
        return
    protocol = flag_values.get("protocol") or (remaining.pop(0) if remaining else "Modbus")
    category = flag_values.get("category") or (remaining.pop(0) if remaining else "Inverter")

    success = generate_webdyn_definition(
        input_file=input_file,
        output_file=output_file,
        manufacturer=manufacturer,
        model=model,
        protocol=protocol,
        category=category,
        report_file=report_file,
    )
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
