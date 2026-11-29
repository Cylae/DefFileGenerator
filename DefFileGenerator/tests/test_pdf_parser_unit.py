"""Unit and adversarial tests for DefFileGenerator.pdf_parser."""

from __future__ import annotations

from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest

from DefFileGenerator import pdf_parser
from DefFileGenerator.pdf_parser import PDFModbusParser, parse_pdf_modbus


def _build_minimal_pdf(num_pages: int = 2) -> bytes:
    """Build a syntactically valid minimal multi-page PDF byte stream."""
    objects: list[bytes] = []
    # Obj 1: Catalog, Obj 2: Pages, Obj 3+: Page objects
    kids_refs = " ".join(f"{3 + i} 0 R" for i in range(num_pages))
    objects.append(b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n")
    objects.append(
        f"2 0 obj\n<< /Type /Pages /Kids [{kids_refs}] /Count {num_pages} >>\nendobj\n".encode()
    )
    for i in range(num_pages):
        objects.append(
            f"{3 + i} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>\nendobj\n".encode()
        )

    out = bytearray(b"%PDF-1.4\n")
    offsets: list[int] = [0]
    for obj in objects:
        offsets.append(len(out))
        out.extend(obj)

    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objects) + 1}\n".encode())
    out.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode())
    out.extend(
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode()
    )
    return bytes(out)


class TestPDFModbusParser:
    """Tests for PDFModbusParser and parse_pdf_modbus."""

    def test_get_page_count_real_pdf_and_error_paths(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        parser = PDFModbusParser()

        # Non-existent file -> 0
        assert parser.get_page_count(tmp_path / "missing.pdf") == 0

        # Real minimal 2-page PDF parsed by pdfplumber
        real_pdf = tmp_path / "two_pages.pdf"
        real_pdf.write_bytes(_build_minimal_pdf(num_pages=2))
        assert parser.get_page_count(real_pdf) == 2

        # Corrupt PDF bytes -> warning + 0
        corrupt_pdf = tmp_path / "corrupt.pdf"
        corrupt_pdf.write_bytes(b"%PDF-1.4\ncorrupted garbage")
        assert parser.get_page_count(corrupt_pdf) == 0

        # Missing pdfplumber -> 0
        monkeypatch.setattr(pdf_parser, "HAS_PDFPLUMBER", False)
        assert parser.get_page_count(real_pdf) == 0

    def test_extract_tables_and_clean_with_mocked_pdfplumber(self, tmp_path: Path) -> None:
        dummy_pdf = tmp_path / "registers.pdf"
        dummy_pdf.write_bytes(b"%PDF-1.4 placeholder")

        page1 = MagicMock()
        page1.extract_tables.return_value = [
            # Metadata box (must be filtered out by Extractor)
            [["Prepared by", "Firmware Team"], ["Doc No", "123"]],
            # Communication settings table (must be filtered out)
            [["Baud Rate", "9600"], ["Parity", "None"]],
            # Real Modbus register table with multiline header and bitfield/FC info
            [
                [
                    "Register\nAddress",
                    "Signal\nName",
                    "Data\nType",
                    "Function\nCode",
                    "Unit",
                    "Scale",
                ],
                ["40001", "Grid Voltage", "U16", "FC03", "V", "0.1"],
                ["40002", "Status Word", "BITFIELD16", "0x04", "", "1"],
            ],
        ]
        page2 = MagicMock()
        page2.extract_tables.return_value = [
            # Continuation table without repeated header
            [
                ["40003", "Active Power", "S32", "FC03", "W", "1"],
            ]
        ]

        mock_pdf = MagicMock()
        mock_pdf.pages = [page1, page2]
        mock_ctx = MagicMock()
        mock_ctx.__enter__.return_value = mock_pdf
        mock_ctx.__exit__.return_value = None

        parser = PDFModbusParser()
        with patch("pdfplumber.open", return_value=mock_ctx):
            raw_tables = parser.extract_tables(dummy_pdf)
            assert len(raw_tables) == 2
            assert len(raw_tables[0]) == 2
            assert raw_tables[1][0]["Register Address"] == "40003"

            cleaned = parser.extract_and_clean(
                dummy_pdf,
                address_offset=10,
                manufacturer="AcmeSolar",
                category="Inverter",
            )
            assert len(cleaned) == 3
            assert cleaned[0]["Address"] == "40011"
            assert cleaned[0]["Manufacturer"] == "AcmeSolar"
            assert cleaned[0]["Category"] == "Inverter"
            assert cleaned[1]["Type"] == "U16"
            assert cleaned[2]["Address"] == "40013"

            # Without manufacturer/category overrides
            cleaned_plain = parser.extract_and_clean(dummy_pdf, address_offset=0)
            assert len(cleaned_plain) == 3
            assert "Manufacturer" not in cleaned_plain[0]

    def test_extract_tables_handles_broken_table_iterator(self) -> None:
        parser = PDFModbusParser()

        def _good_gen():
            yield {"Address": "40001", "Name": "Voltage"}

        def _bad_gen():
            yield {"Address": "40002"}
            raise RuntimeError("corrupt stream")

        def _empty_gen():
            if False:
                yield {}

        with patch.object(
            parser,
            "extract_from_pdf",
            return_value=iter([_empty_gen(), _good_gen(), _bad_gen()]),
        ):
            tables = parser.extract_tables("dummy.pdf")
        assert len(tables) == 1
        assert tables[0][0]["Name"] == "Voltage"

    def test_extract_and_clean_preserves_existing_metadata_and_custom_mapping(
        self, tmp_path: Path
    ) -> None:
        dummy_pdf = tmp_path / "custom.pdf"
        dummy_pdf.write_bytes(b"%PDF-1.4 placeholder")

        page = MagicMock()
        page.extract_tables.return_value = [
            [
                ["MyAddr", "MyLabel", "Type"],
                ["30010", "DC Voltage", "U16"],
            ]
        ]
        mock_pdf = MagicMock()
        mock_pdf.pages = [page]
        mock_ctx = MagicMock()
        mock_ctx.__enter__.return_value = mock_pdf
        mock_ctx.__exit__.return_value = None

        with patch("pdfplumber.open", return_value=mock_ctx):
            rows = parse_pdf_modbus(
                dummy_pdf,
                pages="1",
                address_offset=0,
                manufacturer="VendorX",
                category="Meter",
                mapping={"Address": "MyAddr", "Name": "MyLabel"},
            )
        assert len(rows) == 1
        assert rows[0]["Address"] == "30010"
        assert rows[0]["Name"] == "DC Voltage"
        assert rows[0]["Manufacturer"] == "VendorX"
        assert rows[0]["Category"] == "Meter"

        # Existing Manufacturer/Category in row must not be overwritten
        with patch.object(
            PDFModbusParser,
            "extract_from_pdf",
            return_value=iter([]),
        ):
            parser = PDFModbusParser()
            with patch.object(
                parser._extractor,
                "map_and_clean",
                return_value=iter(
                    [{"Address": "1", "Manufacturer": "Original", "Category": "UPS"}]
                ),
            ):
                preserved = parser.extract_and_clean(
                    dummy_pdf, manufacturer="Override", category="Battery"
                )
        assert preserved[0]["Manufacturer"] == "Original"
        assert preserved[0]["Category"] == "UPS"
