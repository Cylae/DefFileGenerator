"""Tests for Milestone B extraction powerhouse features."""

from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace
from typing import Any

import openpyxl
import pytest

from DefFileGenerator.extractor import Extractor
from DefFileGenerator.extractors.columns import normalize_scaling
from DefFileGenerator.extractors.security import ExtractionError


def test_excel_multisheet_fc_propagation(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws_in = wb.active
    assert ws_in is not None
    ws_in.title = "Input Registers (FC04)"
    ws_in.append(["Address", "Name", "Type", "Unit"])
    ws_in.append([100, "Grid Voltage", "U16", "V"])
    ws_in.append([101, "Grid Current", "U16", "A"])

    ws_hold = wb.create_sheet("Holding Registers")
    ws_hold.append(["Address", "Name", "Type", "RegisterType"])
    ws_hold.append([200, "Power Limit", "U16", ""])
    ws_hold.append([201, "Override Input", "U16", "Input Register"])

    xlsx_path = tmp_path / "multisheet.xlsx"
    wb.save(xlsx_path)

    ext = Extractor()
    tables = ext.extract_from_excel(str(xlsx_path))
    mapped = list(ext.map_and_clean(tables))
    assert len(mapped) == 4
    assert mapped[0]["RegisterType"] == "Input Register"
    assert mapped[1]["RegisterType"] == "Input Register"
    assert mapped[2]["RegisterType"] == "Holding Register"
    assert mapped[3]["RegisterType"] == "Input Register"


def test_borderless_pdf_text_recovery_and_heading_fc(tmp_path: Path) -> None:
    dummy_pdf = tmp_path / "borderless.pdf"
    dummy_pdf.write_bytes(b"%PDF-1.4\n%mock\n")

    class _FakePage:
        def __init__(self, text: str) -> None:
            self._text = text

        def extract_tables(self, **_kwargs: Any) -> list[Any]:
            return []

        def extract_text(self) -> str:
            return self._text

    class _FakePdfCtx:
        def __init__(self) -> None:
            self.pages = [
                _FakePage(
                    "Function Code 04 - Input Registers\n"
                    "100  Active Power    F32   W     RO   x0.1\n"
                    "102  Grid Frequency  U16   Hz    RO   0.01\n"
                    "Holding Registers (FC03)\n"
                    "200  Power Setpoint  U16   %     RW   1\n"
                )
            ]

        def __enter__(self) -> _FakePdfCtx:
            return self

        def __exit__(self, *_args: Any) -> None:
            return None

    fake_pdfplumber = SimpleNamespace(open=lambda _stream: _FakePdfCtx())
    from DefFileGenerator.extractors.pdf import extract_from_pdf

    tables = extract_from_pdf(str(dummy_pdf), has_pdfplumber=True, pdfplumber_mod=fake_pdfplumber)
    mapped = list(Extractor().map_and_clean(tables))
    assert len(mapped) == 3
    assert mapped[0]["Name"] == "Active Power"
    assert mapped[0]["RegisterType"] == "Input Register"
    assert mapped[0]["Factor"] == "0.1"
    assert mapped[1]["Name"] == "Grid Frequency"
    assert mapped[1]["RegisterType"] == "Input Register"
    assert mapped[2]["Name"] == "Power Setpoint"
    assert mapped[2]["RegisterType"] == "Holding Register"


@pytest.mark.parametrize(
    ("raw_gain", "expected_factor", "expected_offset"),
    [
        ("x0.1", "0.1", ""),
        ("/10", "0.1", ""),
        ("10^-2", "0.01", ""),
        ("raw * 0.1 - 40", "0.1", "-40.0"),
        ("0.1 V", "0.1", ""),
    ],
)
def test_normalize_scaling_rich_expressions(
    raw_gain: str, expected_factor: str, expected_offset: str
) -> None:
    row: dict[str, Any] = {"Gain": raw_gain}
    normalize_scaling(row, line=2)
    assert float(row["Factor"]) == pytest.approx(float(expected_factor))
    if expected_offset:
        assert float(row["Offset"]) == pytest.approx(float(expected_offset))


@pytest.mark.parametrize("bad_val", ["abc", "/0", "0", True])
def test_normalize_scaling_strict_rejections(bad_val: Any) -> None:
    with pytest.raises(ExtractionError):
        normalize_scaling({"Gain": bad_val}, line=2)


def test_multilingual_columns_and_canonical_tags() -> None:
    table = [
        {
            "Dirección": "40001",
            "Descripción": "Active Power",
            "Tipo de datos": "F32",
            "Unidad": "kW",
            "Faktor": "x0.1",
        },
        {
            "Dirección": "40003",
            "Descripción": "Total Energy",
            "Tipo de datos": "U32",
            "Unidad": "kWh",
            "Faktor": "1",
        },
    ]

    legacy_rows = list(Extractor().map_and_clean([table], canonical_tags=False))
    assert legacy_rows[0]["Tag"] == "RealPower"
    assert legacy_rows[1]["Tag"] == "EnergyTotal"

    canonical_rows = list(Extractor().map_and_clean([table], canonical_tags=True))
    assert canonical_rows[0]["Tag"] == "P_AC"
    assert canonical_rows[1]["Tag"] == "E_TOT"
