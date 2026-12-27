"""100% full-catalog closed-loop Modbus TCP loopback verification matrix."""

from __future__ import annotations

import json
from pathlib import Path

from DefFileGenerator.io_utils import iter_definition_csvs
from DefFileGenerator.virtual_lab.modbus_sim import (
    VirtualModbusServer,
    build_unit_from_csv,
    verify_definition_loopback,
)

REPO_ROOT = Path(__file__).resolve().parents[2]


def _discover_production_pairs() -> list[tuple[Path, Path]]:
    prod_root = REPO_ROOT / "production"
    csvs = iter_definition_csvs(prod_root)
    pairs: list[tuple[Path, Path]] = []
    for csv_path in csvs:
        ini_path = csv_path.parent.parent / "WebdynSun" / f"{csv_path.stem}.ini"
        if not ini_path.is_file():
            fallback = csv_path.with_suffix(".ini")
            ini_path = fallback
        assert ini_path.is_file(), f"Missing companion .ini for production CSV: {csv_path}"
        pairs.append((csv_path, ini_path))
    return pairs


def _discover_catalog_pairs() -> list[tuple[Path, Path]]:
    cat_root = REPO_ROOT / "catalog"
    csvs = iter_definition_csvs(cat_root)
    ini_by_csv: dict[Path, Path] = {}
    for index_path in sorted(cat_root.rglob("definitions.index.json")):
        if "sources" in index_path.parts:
            continue
        payload = json.loads(index_path.read_text(encoding="utf-8"))
        for model_entry in payload.get("models", []):
            files = model_entry.get("files", {})
            csv_names = [name for name in files if name.endswith(".csv")]
            ini_names = [name for name in files if name.endswith(".ini")]
            if csv_names and ini_names:
                csv_file = (index_path.parent / csv_names[0]).resolve()
                ini_file = (index_path.parent / ini_names[0]).resolve()
                ini_by_csv[csv_file] = ini_file

    pairs: list[tuple[Path, Path]] = []
    for csv_path in csvs:
        ini_path = ini_by_csv.get(csv_path.resolve(), csv_path.with_suffix(".ini"))
        assert ini_path.is_file(), f"Missing companion .ini for catalog CSV: {csv_path}"
        pairs.append((csv_path, ini_path))
    return pairs


def test_full_production_and_catalog_loopback_matrix() -> None:
    """Every production and catalog CSV+INI definition passes full-file Modbus TCP loopback."""
    production_pairs = _discover_production_pairs()
    catalog_pairs = _discover_catalog_pairs()
    assert len(production_pairs) >= 600
    assert len(catalog_pairs) >= 20

    all_pairs = production_pairs + catalog_pairs
    failures: list[tuple[str, list[str]]] = []
    total_csv_signals = 0
    total_ini_signals = 0

    with VirtualModbusServer({}) as server:
        for csv_path, ini_path in all_pairs:
            report = verify_definition_loopback(
                csv_path,
                ini_path,
                max_registers=None,
                skip_non_numeric=False,
                server=server,
            )
            total_csv_signals += int(report["csv_signals_verified"])
            total_ini_signals += int(report["ini_signals_verified"])
            if not report["passed"]:
                failures.append((csv_path.relative_to(REPO_ROOT).as_posix(), report["mismatches"]))

    assert not failures, f"{len(failures)} definitions failed loopback: {failures[:10]}"
    assert total_csv_signals > 100_000
    assert total_ini_signals > 100_000


def test_build_unit_from_csv_handles_overlaps_and_bitfields(tmp_path: Path) -> None:
    """Compatible bit/byte slices merge cleanly while conflicting overlaps are skipped safely."""
    csv_path = tmp_path / "OTH_Lab_Overlap.csv"
    csv_path.write_bytes(
        "\r\n".join(
            [
                "Modbus;Other;Lab;Overlap;;;;;;;",
                "1;3;10_0_4;BITS;;LowNibble;;1.000000;0.000000;;4",
                "2;3;10_12_4;BITS;;HighNibble;;1.000000;0.000000;;4",
                "3;3;20;U16;;WholeWord;;1.000000;0.000000;;4",
                "4;3;20_0_1;BITS;;ConflictingBit;;1.000000;0.000000;;4",
                "5;3;30_0;U8;;HighByte;;1.000000;0.000000;;4",
                "6;3;30_1;I8;;LowByte;;1.000000;0.000000;;4",
            ]
        ).encode("utf-8")
        + b"\r\n"
    )
    synth = build_unit_from_csv(csv_path, max_registers=None)
    assert synth.skipped_count == 1
    assert "LowNibble" in synth.expected_values
    assert "HighNibble" in synth.expected_values
    assert "WholeWord" in synth.expected_values
    assert "HighByte" in synth.expected_values
    assert "LowByte" in synth.expected_values
    assert "ConflictingBit" not in synth.expected_values
    assert {"LowNibble", "HighNibble", "HighByte"} <= synth.bit_slice_labels

    report = verify_definition_loopback(csv_path, max_registers=None)
    assert report["passed"] is True, report["mismatches"]
    assert report["skipped_count"] == 1
