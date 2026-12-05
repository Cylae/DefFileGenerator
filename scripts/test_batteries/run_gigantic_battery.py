"""Exercise large local fixtures and report timings for the generator."""

import argparse
import logging
import sys
from pathlib import Path
from time import perf_counter

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from defusedxml.common import DefusedXmlException

from DefFileGenerator.def_gen import Generator, GeneratorConfig, run_generator
from DefFileGenerator.extractor import Extractor
from DefFileGenerator.tests.fixture_paths import BATTERY_OUTPUTS, STRESS_FIXTURES


def run_gigantic_battery(
    output_dir: Path = BATTERY_OUTPUTS / "gigantic",
    fixtures_dir: Path = STRESS_FIXTURES,
) -> dict[str, float | int | str]:
    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
    output_dir.mkdir(parents=True, exist_ok=True)
    results: dict[str, float | int | str] = {}

    config = GeneratorConfig(
        input_file=str(fixtures_dir / "stress.csv"),
        manufacturer="StressCorp",
        model="Gigantic3000",
    )
    for metric, file_name, offset in (
        ("csv_performance_5000_rows", "output.csv", 0),
        ("address_offset_stress", "output_offset.csv", -100),
    ):
        start = perf_counter()
        config.address_offset = offset
        config.output = str(output_dir / file_name)
        if not run_generator(config):
            raise RuntimeError(f"CSV generation failed for {metric}")
        results[metric] = perf_counter() - start

    extractor = Extractor()
    for label, suffix, expected_size, extract in (
        ("excel", "xlsx", 5000, extractor.extract_from_excel),
        ("xml", "xml", 5000, extractor.extract_from_xml),
        ("pdf", "pdf", 100, extractor.extract_from_pdf),
    ):
        fixture = fixtures_dir / f"stress.{suffix}"
        if not fixture.is_file():
            results[f"{label}_status"] = f"Input not available: {fixture}"
            continue
        start = perf_counter()
        count = sum(1 for _ in extractor.map_and_clean(extract(str(fixture))))
        if count == 0:
            raise RuntimeError(f"No registers extracted from {fixture}")
        results[f"{label}_extraction_{expected_size}_rows"] = perf_counter() - start
        results[f"{label}_mapped_count"] = count

    security_fixture = STRESS_FIXTURES / "xxe.xml"
    if not security_fixture.is_file():
        raise FileNotFoundError(security_fixture)
    try:
        for table in extractor.extract_from_xml(str(security_fixture)):
            list(table)
    except DefusedXmlException:
        results["xxe_security_test"] = "Unsafe XML rejected"
    else:
        raise RuntimeError("The secure XML extractor accepted the restricted fixture")

    generator = Generator()
    test_types = (
        "unsigned int 16 big endian",
        "float32 swap",
        "signed integer 64 word swap",
        "uint32 big",
        "U16_WB",
        "STR50",
        "IP",
        "IPV6",
        "MAC",
        "bits",
        "uint8",
        "double",
    )
    start = perf_counter()
    for _ in range(1000):
        for type_name in test_types:
            generator.normalize_type(type_name)
    results["type_normalization_12000_calls"] = perf_counter() - start
    return results


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, default=BATTERY_OUTPUTS / "gigantic")
    parser.add_argument("--fixtures-dir", type=Path, default=STRESS_FIXTURES)
    args = parser.parse_args()
    try:
        results = run_gigantic_battery(args.output_dir, args.fixtures_dir)
    except (OSError, RuntimeError) as error:
        parser.exit(1, f"{parser.prog}: {error}\n")
    for metric, value in results.items():
        print(f"{metric}: {value}")


if __name__ == "__main__":
    main()
