"""Exercise boundary cases without modifying the checked-in input CSVs."""

import argparse
import csv
import logging
import sys
from pathlib import Path

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from DefFileGenerator.def_gen import GeneratorConfig, run_generator
from DefFileGenerator.extractor import Extractor
from DefFileGenerator.tests.fixture_paths import BATTERY_OUTPUTS, TORTURE_FIXTURES


def run_torture_battery(output_dir: Path = BATTERY_OUTPUTS / "torture") -> None:
    logging.basicConfig(level=logging.INFO)
    output_dir.mkdir(parents=True, exist_ok=True)

    source = TORTURE_FIXTURES / "ambiguous.csv"
    extractor = Extractor()
    mapped = list(extractor.map_and_clean(extractor.extract_from_csv(str(source))))
    if len(mapped) < 4:
        raise RuntimeError(f"Ambiguous column mapping produced only {len(mapped)} registers")
    print(f"Mapped {len(mapped)} rows from ambiguous columns")
    for row in mapped:
        print(f"  {row.get('Name')} -> {row.get('Address')} ({row.get('Type')})")

    config = GeneratorConfig(
        input_file=str(source),
        output=str(output_dir / "output.csv"),
        manufacturer="TortureMfg",
        model="Extreme",
        address_offset=1_000_000,
        strict_validation=True,
    )
    if run_generator(config, input_data=mapped):
        raise RuntimeError("The out-of-range register offset was accepted")
    print("Out-of-range register offset rejected")

    config.input_file = str(TORTURE_FIXTURES / "str_test.csv")
    config.address_offset = 50
    result = output_dir / "output_str.csv"
    config.output = str(result)
    if not run_generator(config):
        raise RuntimeError("String definition generation failed")

    with result.open(encoding="utf-8", newline="") as stream:
        reader = csv.reader(stream, delimiter=";")
        next(reader, None)
        if not any(len(row) > 2 and row[2] == "150_20" for row in reader):
            raise RuntimeError("String expansion did not preserve the offset and length")
    print("STR<n> expansion with offset succeeded")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, default=BATTERY_OUTPUTS / "torture")
    args = parser.parse_args()
    try:
        run_torture_battery(args.output_dir)
    except (OSError, RuntimeError) as error:
        parser.exit(1, f"{parser.prog}: {error}\n")


if __name__ == "__main__":
    main()
