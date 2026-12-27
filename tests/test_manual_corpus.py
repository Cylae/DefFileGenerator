"""Reproducible, generated vendor manuals. No binary fixtures or network access."""

from __future__ import annotations

import csv
import json
import random
import zipfile
from pathlib import Path

import pytest
from defusedxml.common import DTDForbidden
from openpyxl import Workbook

from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
from DefFileGenerator.extractor import ExtractionError, Extractor
from DefFileGenerator.production_governor import verify_file_pillars


def _pdf_manual() -> bytes:
    """Produce two ruled tables with text glyphs and no repeated heading on page two."""
    pages = [
        [
            ("Address", "Description", "Format", "Factor"),
            ("0", "Phase voltage", "FLOAT", "0.1"),
            ("2", "Phase current", "float32", "1"),
        ],
        [("4", "Reserved", "U16", "1"), ("65532", "Lifetime", "U64", "0.001")],
    ]
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [4 0 R 6 0 R] /Count 2 >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    for rows in pages:
        objects.append(
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            b"/Resources << /Font << /F1 3 0 R >> >> "
            + f"/Contents {len(objects) + 2} 0 R >>".encode()
        )
        columns = [40, 145, 315, 410, 530]
        lines = [f"{x} 710 m {x} {710 - 25 * len(rows)} l S" for x in columns]
        for i in range(len(rows) + 1):
            y = 710 - 25 * i
            lines.append(f"40 {y} m 530 {y} l S")
        for i, row in enumerate(rows):
            for x, value in zip(columns[:-1], row, strict=True):
                lines.append(f"BT /F1 10 Tf {x + 5} {694 - 25 * i} Td ({value}) Tj ET")
        content = ("\n".join(lines) + "\n").encode()
        objects.append(f"<< /Length {len(content)} >>\nstream\n".encode() + content + b"endstream")
    data = bytearray(b"%PDF-1.4\n")
    offsets = []
    for number, body in enumerate(objects, 1):
        offsets.append(len(data))
        data.extend(f"{number} 0 obj\n".encode() + body + b"\nendobj\n")
    xref = len(data)
    count = len(objects) + 1
    data.extend(f"xref\n0 {count}\n0000000000 65535 f \n".encode())
    for offset in offsets:
        data.extend(f"{offset:010d} 00000 n \n".encode())
    data.extend(f"trailer\n<< /Size {count} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode())
    return bytes(data)


def _generate(source: Path, destination: Path) -> bool:
    parser = Extractor()
    reader = {
        ".pdf": parser.extract_from_pdf,
        ".xlsx": parser.extract_from_excel,
        ".json": parser.extract_from_json,
        ".xml": parser.extract_from_xml,
        ".txt": parser.extract_from_csv,
        ".csv": parser.extract_from_csv,
    }[source.suffix]
    generator = Generator(strict=True)
    rows = generator.process_rows(parser.map_and_clean(reader(str(source))))
    return generator.write_output_csv(
        str(destination),
        rows,
        CSVHeaderConfig(manufacturer="Virtual", model="Manual"),
        validation_strict=True,
    )


def _generate_twice(source: Path) -> list[list[str]]:
    output = source.parent / "INV_Virtual_Manual.csv"
    assert _generate(source, output)
    original = output.read_bytes()
    assert _generate(source, output)
    assert output.read_bytes() == original
    valid, issues = verify_file_pillars(output, strict_crlf=True)
    assert valid, issues
    with output.open(encoding="utf-8", newline="") as stream:
        return list(csv.reader(stream, delimiter=";"))[1:]


def test_real_pdf_continuation_types_scaling_and_boundary(tmp_path: Path) -> None:
    source = tmp_path / "inverter.pdf"
    source.write_bytes(_pdf_manual())
    parser = Extractor()
    extracted = list(parser.map_and_clean(parser.extract_from_pdf(str(source))))
    assert [(r["Name"], r["Action"]) for r in extracted if r["Address"] == "4"] == [
        ("Reserved", "0")
    ]
    rows = _generate_twice(source)
    assert [(r[2], r[3], r[7]) for r in rows] == [
        ("0", "F32", "0.100000"),
        ("2", "F32", "1.000000"),
        ("65532", "U64", "0.001000"),
    ]
    assert [r[0] for r in rows] == ["1", "2", "3"]
    assert all(r[5] != "Reserved" for r in rows)


def test_merged_xlsx_with_uncached_formula_and_hex(tmp_path: Path) -> None:
    source = tmp_path / "battery.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["Modbus Address", "Group", None, None])
    sheet.merge_cells("A1:A2")
    sheet.merge_cells("B1:D1")
    sheet.append([None, "Signal Name", "Data Type", "Gain"])
    sheet.append(['=HEX2DEC("00FF")', "Charge", "S16", 10])
    sheet.append(["=A3+1", "Discharge", "float32", 100])
    book.save(source)
    rows = _generate_twice(source)
    assert [(r[2], r[3], r[7]) for r in rows] == [
        ("255", "I16", "0.100000"),
        ("256", "F32", "0.010000"),
    ]


@pytest.mark.parametrize(
    ("encoding", "delimiter", "suffix"),
    [("cp1252", ";", ".csv"), ("utf-16", "\t", ".txt"), ("utf-8-sig", ",", ".csv")],
)
def test_seeded_manual_variants(tmp_path: Path, encoding: str, delimiter: str, suffix: str) -> None:
    seed = random.Random(7624)
    source = tmp_path / f"thermal{suffix}"
    expected = []
    with source.open("w", encoding=encoding, newline="") as stream:
        writer = csv.writer(stream, delimiter=delimiter)
        writer.writerow(["Adresse", "Description", "Data Type", "Unit", "Factor"])
        for i in range(64):
            raw, normalized = seed.choice(
                [("FLOAT", "F32"), ("float32", "F32"), ("S16", "I16"), ("U64", "U64")]
            )
            addr = seed.randrange(4) + i * 8
            name = seed.choice(["Température", "Température;ambiante", "=1+2", "Capteur\nA"])
            writer.writerow([hex(addr), f"{name} {i}", raw, "°C", "0.01"])
            expected.append((str(addr), normalized, "°C", "0.010000"))
    rows = _generate_twice(source)
    assert [(r[2], r[3], r[9], r[7]) for r in rows] == expected
    assert any("Température" in r[5] for r in rows)
    assert all(not r[5].startswith("=") for r in rows)


def test_json_fc_and_zero_factor_are_preserved(tmp_path: Path) -> None:
    source = tmp_path / "meter.json"
    item = {"address": 0, "name": "Sensor", "data_type": "I32", "scale_factor": 0}
    source.write_text(json.dumps({"input_registers": [item]}), encoding="utf-8")
    rows = _generate_twice(source)
    assert [(r[1], r[2], r[3], r[7]) for r in rows] == [("4", "0", "I32", "0.000000")]


@pytest.mark.parametrize(
    ("suffix", "data", "error"),
    [
        (".csv", b"\xef\xbb\xbfName,Address,Type\nA,0,U16\n\xff,1,I16", ExtractionError),
        (".txt", b"Name\tAddress\tType\nA\t0\tU16\nB\t1\tI\x0016", ExtractionError),
        (".csv", b"Address,Name,Type\n0,Good,U16\n1," + b"A" * 200_000 + b",U16", ExtractionError),
        (".json", b'{"registers":[{"address":10,"name":"A"},', ExtractionError),
        (".xml", b'<!DOCTYPE m [<!ENTITY x "x">]><m>&x;</m>', DTDForbidden),
    ],
    ids=["broken-utf8", "embedded-nul", "oversized-field", "broken-json", "forbidden-dtd"],
)
def test_corrupt_manual_never_replaces_previous_output(
    tmp_path: Path, suffix: str, data: bytes, error: type[Exception]
) -> None:
    source = tmp_path / f"broken{suffix}"
    source.write_bytes(data)
    target = tmp_path / "INV_Virtual_Manual.csv"
    target.write_bytes(b"prior definition")
    with pytest.raises(error):
        _generate(source, target)
    assert target.read_bytes() == b"prior definition"
    assert set(tmp_path.iterdir()) == {source, target}


def test_compressed_sheet_expansion_limit(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    source = tmp_path / "expanded.xlsx"
    with zipfile.ZipFile(source, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("xl/worksheets/sheet1.xml", b" " * 1_000_001)
    monkeypatch.setattr("DefFileGenerator.extractor.MAX_EXCEL_ARCHIVE_MEMBER_BYTES", 1_000_000)
    output = tmp_path / "INV_Virtual_Manual.csv"
    with pytest.raises(ExtractionError, match="expanded archive member"):
        _generate(source, output)
    assert not output.exists()


@pytest.mark.parametrize("suffix", [".pdf", ".json", ".xml", ".txt"])
def test_oversize_manual_aborts_before_parsing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, suffix: str
) -> None:
    source = tmp_path / f"oversize{suffix}"
    with source.open("wb") as stream:
        stream.truncate(8_388_609)
    monkeypatch.setattr("DefFileGenerator.extractor.MAX_DOCUMENT_INPUT_BYTES", 8_388_608)
    output = tmp_path / "INV_Virtual_Manual.csv"
    with pytest.raises(ExtractionError, match="maximum input size"):
        _generate(source, output)
    assert not output.exists()


@pytest.mark.parametrize("selection", ["1-9", "9-1", "1,2,1", [1, "2-1"]])
def test_pdf_page_budget_is_checked_before_expansion(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, selection: str | list[int | str]
) -> None:
    source = tmp_path / "selection.pdf"
    source.write_bytes(_pdf_manual())
    monkeypatch.setattr("DefFileGenerator.extractor.MAX_PDF_PAGES", 2)
    with pytest.raises(ExtractionError, match="page limit"):
        list(Extractor().extract_from_pdf(str(source), selection))


def test_oversize_merged_region_rejected_before_excel_load(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "merged.xlsx"
    workbook = Workbook()
    workbook.active.merge_cells("B2:K11")
    workbook.save(source)
    monkeypatch.setattr("DefFileGenerator.extractor.MAX_EXCEL_SHEET_CELLS", 99)

    def unexpected_load(*args, **kwargs):
        pytest.fail("Workbook expansion began before merge dimensions were validated")

    monkeypatch.setattr("openpyxl.load_workbook", unexpected_load)
    with pytest.raises(ExtractionError, match="merged"):
        _generate(source, tmp_path / "INV_Virtual_Manual.csv")


@pytest.mark.parametrize(
    ("suffix", "data"),
    [
        (".csv", b"Address,Name,Type,Factor\n0,Good,U16,1\n1,Missing,U16"),
        (".csv", b"Address,Name,Type\n0,Good,U16\n1,\x81,U16"),
        (".xml", b"<register><Address>0</Address><Address>1</Address><Name>A</Name></register>"),
    ],
)
def test_incomplete_or_ambiguous_records_preserve_output(
    tmp_path: Path, suffix: str, data: bytes
) -> None:
    source = tmp_path / f"ambiguous{suffix}"
    source.write_bytes(data)
    target = tmp_path / "INV_Virtual_Manual.csv"
    target.write_bytes(b"prior definition")
    with pytest.raises(ExtractionError):
        _generate(source, target)
    assert target.read_bytes() == b"prior definition"
