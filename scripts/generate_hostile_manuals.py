#!/usr/bin/env python3
"""Generate a small, deterministic corpus of hostile synthetic register manuals."""

from __future__ import annotations

import argparse
import csv
import io
import os
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Final

MAX_COUNT: Final = 50
MAX_FILE_BYTES: Final = 64 * 1024
ROWS_PER_FILE: Final = 6


@dataclass(frozen=True)
class ManualVariant:
    """One fixed CSV dialect used by the generated corpus."""

    delimiter: str
    encoding: str
    line_terminator: str
    headers: tuple[str, ...]


VARIANTS: Final[tuple[ManualVariant, ...]] = (
    ManualVariant(
        ",",
        "utf-8",
        "\r\n",
        ("Register Type", "Address", "Description", "Data Type", "Unit", "Action", "Factor"),
    ),
    ManualVariant(
        ";",
        "utf-8-sig",
        "\n",
        (
            "Function Code",
            "Register Address",
            "Description",
            "Data Format",
            "Eng Unit",
            "Access",
            "Multiplier",
        ),
    ),
    ManualVariant(
        "\t",
        "utf-16",
        "\r\n",
        ("register_type", "addr", "parameter name", "datatype", "unité", "read/write", "factor"),
    ),
    ManualVariant(
        ";",
        "cp1252",
        "\n",
        ("FC", "address (dec)", "désignation", "type de données", "unite", "action", "coef_a"),
    ),
    ManualVariant(
        ",",
        "utf-8-sig",
        "\r\n",
        (
            "function code",
            "start register",
            "signal name",
            "format",
            "units",
            "read/write",
            "scale",
        ),
    ),
)


def _bounded_count(value: str) -> int:
    try:
        count = int(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError("count must be an integer") from exc
    if not 1 <= count <= MAX_COUNT:
        raise argparse.ArgumentTypeError(f"count must be between 1 and {MAX_COUNT}")
    return count


def _rows_for(index: int) -> tuple[tuple[str, ...], ...]:
    """Return six fixed rows containing the parser stress cases."""
    base_address = 1000 + (index * 100)
    return (
        ("Holding Register", str(base_address), f"Voltage {index}", "U16", "V", "RO", "1"),
        (
            "Holding Register",
            str(base_address + 1),
            f"Collision primary {index}",
            "U32",
            "W",
            "RO",
            "0.1",
        ),
        (
            "Holding Register",
            str(base_address + 1),
            f"Collision duplicate {index}",
            "U32",
            "W",
            "RO",
            "0.1",
        ),
        (
            "Holding Register",
            str(base_address + 2),
            f"Reserved / Réserve {index}",
            "U16",
            "",
            "0",
            "1",
        ),
        (
            "Input Register",
            str(base_address + 3),
            f"Energy total 64-bit {index}",
            "U64",
            "Wh",
            "RO",
            "1",
        ),
        (
            "Input Register",
            str(base_address + 7),
            f"Signed counter 64-bit {index}",
            "I64",
            "Wh",
            "RO",
            "1",
        ),
    )


def _render_csv(index: int) -> bytes:
    variant = VARIANTS[index % len(VARIANTS)]
    output = io.StringIO(newline="")
    writer = csv.writer(
        output,
        delimiter=variant.delimiter,
        lineterminator=variant.line_terminator,
        quoting=csv.QUOTE_MINIMAL,
    )
    writer.writerow(variant.headers)
    writer.writerows(_rows_for(index))
    encoded = output.getvalue().encode(variant.encoding)
    if len(encoded) > MAX_FILE_BYTES:
        raise ValueError(f"generated manual exceeds {MAX_FILE_BYTES} bytes")
    return encoded


def _atomic_write(path: Path, payload: bytes) -> None:
    temporary_path = path.with_name(f".{path.name}.tmp")
    try:
        with temporary_path.open("wb") as handle:
            handle.write(payload)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temporary_path, path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def generate_corpus(count: int, output_dir: Path) -> tuple[Path, ...]:
    """Generate exactly ``count`` files below ``output_dir`` and nowhere else."""
    output_dir = output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    if not output_dir.is_dir():
        raise NotADirectoryError(output_dir)
    if any(output_dir.iterdir()):
        raise ValueError(f"output directory must be empty: {output_dir}")

    generated: list[Path] = []
    for index in range(count):
        output_path = output_dir / f"hostile_manual_{index + 1:03d}.csv"
        _atomic_write(output_path, _render_csv(index))
        generated.append(output_path)
    return tuple(generated)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--count",
        type=_bounded_count,
        required=True,
        help=f"number of manuals to generate (1-{MAX_COUNT})",
    )
    parser.add_argument("--out", type=Path, required=True, help="local output directory")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if args.out.exists() and not args.out.is_dir():
        raise SystemExit(f"error: output path is not a directory: {args.out}")
    generate_corpus(args.count, args.out)
    print(f"Generated {args.count} hostile CSV manuals.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
