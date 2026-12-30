"""MCX decoding boundaries and publication guards."""

import hashlib
import json
from contextlib import nullcontext
from pathlib import Path
from unittest.mock import Mock

import pytest

from scripts import build_lettel_bundle as bundle
from scripts import generate_lettel_mcx as mcx


def test_measurement_types_and_history(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    raw = b"table fixture"
    meta = tmp_path / "sources.json"
    meta.write_text(
        json.dumps({"test_table_modbus_fr.pdf": {"sha256": hashlib.sha256(raw).hexdigest()}})
    )
    monkeypatch.setattr(mcx, "SOURCES", meta)
    monkeypatch.setitem(mcx.TABLES, "MCX2-6MOD", ("test", 1, 7))
    cells = [
        ["Tension", "4", "Nombre\nà virgule\nflottante", "V", "80", "00"],
        ["Demande", "4", "Réserve", "A", "80", "92"],
        ["Courant", "4", "Float", "A", "90", "06"],
        ["Energy", "20", "Float", "kWh", "0A", "0C"],
    ]
    page = Mock()
    page.extract_tables.return_value = [cells]
    monkeypatch.setattr(mcx.pdfplumber, "open", lambda _: nullcontext(Mock(pages=[page])))
    rows = mcx.parse_table("MCX2-6MOD", raw)
    assert [int(r["Info2"]) for r in rows] == [2572, 2574, 2576, 2578, 2580, 32768, 36870]
    assert [r["Name"] for r in rows] == [
        "Energy total",
        "Energy T1",
        "Energy T2",
        "Energy T3",
        "Energy T4",
        "A1 Tension",
        "A2 Courant",
    ]
    assert all(r["Info1"] == "4" and r["Info3"] == "F32" and r["Action"] == "4" for r in rows)
    cells.append(cells[0])
    with pytest.raises(ValueError, match="Invalid"):
        mcx.parse_table("MCX2-6MOD", raw)


def test_refuse_modified_pdf_and_existing_archive(tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="Unreviewed"):
        mcx.parse_table("MCX4", b"unknown")
    output = tmp_path / "existing.zip"
    output.write_bytes(b"keep")
    with pytest.raises(FileExistsError):
        bundle.build(tmp_path, output)
    assert output.read_bytes() == b"keep"


def test_reject_partial_loopback(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    profile = tmp_path / "test.csv"
    profile.write_text("Modbus;Meter;Lettel;Test;;;;;;;\n1;4;0;F32;;Voltage;;1;0;V;4\n")
    monkeypatch.setattr(
        bundle,
        "verify_definition_loopback",
        Mock(return_value={"passed": True, "csv_signals_verified": 1, "ini_signals_verified": 0}),
    )
    with pytest.raises(ValueError, match="Partial loopback"):
        bundle.verify_pair(profile, tmp_path / "test.ini")
