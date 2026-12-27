"""Universal document extraction, table intelligence, and OCR gate tests.

All synthetic .md, .html, .docx, .yaml, SunSpec model_*.json, PDF, and XLSX
fixtures are generated dynamically inside tmp_path (zero binary fixtures).
"""

from __future__ import annotations

import json
import sys
import zipfile
from collections.abc import Sequence
from pathlib import Path
from typing import Any

import openpyxl
import pytest

import DefFileGenerator.extractor as extractor_mod
import DefFileGenerator.extractors as extractors_pkg
from DefFileGenerator.batch_parser import BatchModbusParser
from DefFileGenerator.error_codes import get_error_code_spec
from DefFileGenerator.extractor import (
    SUPPORTED_EXTRACT_EXTENSIONS,
    ExtractionError,
    Extractor,
    OCRTableResult,
    PytesseractOCRBackend,
    RapidOCRBackend,
    get_ocr_backend,
    register_ocr_backend,
    unregister_ocr_backend,
)
from DefFileGenerator.extractors.ocr import ocr_tables_to_row_dicts
from DefFileGenerator.extractors.yaml_sunspec import extract_sunspec_model_dict


def _build_pdf_with_tables_and_text(pages: list[dict[str, Any]]) -> bytes:
    """Build a minimal valid multi-page PDF with vector tables and text headings."""
    objects: list[bytes] = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"",  # Placeholder for /Pages
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    page_refs: list[str] = []

    for page_spec in pages:
        page_obj_num = len(objects) + 1
        content_obj_num = len(objects) + 2
        page_refs.append(f"{page_obj_num} 0 R")
        objects.append(
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            b"/Resources << /Font << /F1 3 0 R >> >> "
            + f"/Contents {content_obj_num} 0 R >>".encode()
        )

        lines: list[str] = []
        y_cursor = 750
        heading = page_spec.get("heading")
        if heading:
            lines.append(f"BT /F1 12 Tf 40 {y_cursor} Td ({heading}) Tj ET")
            y_cursor -= 30

        rows: list[tuple[str, ...]] = page_spec.get("rows") or []
        if rows:
            num_cols = len(rows[0])
            col_width = 480 // num_cols
            col_xs = [40 + i * col_width for i in range(num_cols + 1)]
            row_height = 24
            top_y = y_cursor
            bottom_y = top_y - row_height * len(rows)
            for x in col_xs:
                lines.append(f"{x} {top_y} m {x} {bottom_y} l S")
            for r_i in range(len(rows) + 1):
                y = top_y - row_height * r_i
                lines.append(f"{col_xs[0]} {y} m {col_xs[-1]} {y} l S")
            for r_i, row in enumerate(rows):
                for c_i, cell in enumerate(row):
                    safe_cell = str(cell).replace("(", "\\(").replace(")", "\\)")
                    lines.append(
                        f"BT /F1 9 Tf {col_xs[c_i] + 4} {top_y - 16 - row_height * r_i} Td ({safe_cell}) Tj ET"
                    )
            y_cursor = bottom_y - 24

        for note in page_spec.get("notes") or []:
            safe_note = str(note).replace("(", "\\(").replace(")", "\\)")
            lines.append(f"BT /F1 9 Tf 40 {y_cursor} Td ({safe_note}) Tj ET")
            y_cursor -= 14

        content = ("\n".join(lines) + "\n").encode("latin-1", errors="replace")
        objects.append(f"<< /Length {len(content)} >>\nstream\n".encode() + content + b"endstream")

    kids = " ".join(page_refs)
    objects[1] = f"<< /Type /Pages /Kids [{kids}] /Count {len(page_refs)} >>".encode()

    out = bytearray(b"%PDF-1.4\n")
    offsets: list[int] = []
    for num, body in enumerate(objects, start=1):
        offsets.append(len(out))
        out.extend(f"{num} 0 obj\n".encode() + body + b"\nendobj\n")
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode())
    for off in offsets:
        out.extend(f"{off:010d} 00000 n \n".encode())
    out.extend(
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode()
    )
    return bytes(out)


def _build_scanned_empty_pdf() -> bytes:
    """Build a valid 1-page PDF with zero extractable text or vector tables."""
    return _build_pdf_with_tables_and_text([{"heading": None, "rows": [], "notes": []}])


def _build_minimal_docx(
    body_xml: str,
    *,
    footnotes_xml: str | None = None,
    extra_members: dict[str, bytes] | None = None,
) -> bytes:
    """Build a minimal OOXML .docx ZIP archive dynamically in memory."""
    import io

    buf = io.BytesIO()
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{body_xml}</w:body>"
        "</w:document>"
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        "</Types>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        "</Relationships>"
    )
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", doc_xml)
        if footnotes_xml is not None:
            zf.writestr("word/footnotes.xml", footnotes_xml)
        if extra_members:
            for member_name, payload in extra_members.items():
                zf.writestr(member_name, payload)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# 1. Canonical Dispatch & Hook Preservation
# ---------------------------------------------------------------------------


def test_extractor_monkeypatch_hooks_and_dispatch_facade(tmp_path: Path) -> None:
    for attr in (
        "MAX_PDF_PAGES",
        "MAX_DOCUMENT_INPUT_BYTES",
        "MAX_EXCEL_ARCHIVE_BYTES",
        "MAX_EXCEL_ARCHIVE_MEMBER_BYTES",
        "MAX_EXCEL_SHEET_CELLS",
        "HAS_OPENPYXL",
        "HAS_PDFPLUMBER",
        "HAS_DEFUSEDXML",
        "_check_excel_archive",
        "_check_merged_ranges",
    ):
        assert hasattr(extractor_mod, attr)
        assert hasattr(extractors_pkg, attr)

    md_file = tmp_path / "device.md"
    md_file.write_text(
        "| Address | Name | Type |\n|---|---|---|\n| 10 | Volt | U16 |\n", encoding="utf-8"
    )
    discovered = BatchModbusParser().discover_files(tmp_path)
    assert discovered == [md_file]
    assert set(SUPPORTED_EXTRACT_EXTENSIONS) >= {
        ".pdf",
        ".xlsx",
        ".xls",
        ".xlsm",
        ".xltx",
        ".xltm",
        ".csv",
        ".tsv",
        ".txt",
        ".xml",
        ".json",
        ".md",
        ".html",
        ".htm",
        ".docx",
        ".yaml",
        ".yml",
    }
    ext = Extractor()
    rows = list(ext.map_and_clean(ext.extract_file(md_file)))
    assert [(r["Address"], r["Name"], r["Type"]) for r in rows] == [("10", "Volt", "U16")]


# ---------------------------------------------------------------------------
# 2. Markdown (.md)
# ---------------------------------------------------------------------------


def test_markdown_pipe_grid_and_heading_fc_propagation(tmp_path: Path) -> None:
    md_path = tmp_path / "inverter.md"
    md_path.write_text(
        """# Device Modbus Map

```markdown
# Coil
| Address | Name | Type |
|---|---|---|
| 9999 | FakeCodeBlock | U16 |
```

## FC04 - Input Registers
| Address | Name | Type | Unit | Factor |
| :--- | :--- | :---: | :---: | ---: |
| 30001 | Grid\\|Voltage 1) | U16 | V | |
| 30002 | Active Power | F32 | W | 1 |

### Holding
+---------+------------------+------+------+
| Address | Name             | Type | Unit |
+=========+==================+======+======+
| 40001   | Power Limit      | U16  | %    |
|         | Setpoint         |      |      |
+---------+------------------+------+------+

#### Discrete
| Address | Name | Type |
|---|---|---|
| 100 | Door Open | BITS |

1) Scale factor: 0.1
""",
        encoding="utf-8",
    )

    ext = Extractor()
    mapped = list(ext.map_and_clean(ext.extract_file(md_path)))
    assert [(r["Address"], r["RegisterType"], r["Type"]) for r in mapped] == [
        ("30001", "Input Register", "U16"),
        ("30002", "Input Register", "F32"),
        ("40001", "Holding Register", "U16"),
        ("100_0_16", "Discrete Input", "BITS"),
    ]
    assert mapped[0]["Name"] == "Grid|Voltage"
    assert float(mapped[0]["Factor"]) == pytest.approx(0.1)
    assert mapped[0]["footnotes"] == [{"marker": "1", "text": "Scale factor: 0.1"}]
    assert mapped[2]["Name"] == "Power Limit Setpoint"


def test_markdown_rejects_nul_and_oversized_files(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    nul_md = tmp_path / "nul.md"
    nul_md.write_bytes(b"| Address | Name |\n|---|---|\n| 1 | A\x00B |\n")
    with pytest.raises(ExtractionError, match="NUL"):
        list(Extractor().extract_file(nul_md))

    big_md = tmp_path / "big.md"
    big_md.write_text("x" * 256, encoding="utf-8")
    monkeypatch.setattr(extractor_mod, "MAX_DOCUMENT_INPUT_BYTES", 64)
    with pytest.raises(ExtractionError, match="maximum input size"):
        list(Extractor().extract_file(big_md))


# ---------------------------------------------------------------------------
# 3. HTML (.html, .htm)
# ---------------------------------------------------------------------------


def test_html_colspan_rowspan_caption_headings_and_safety(tmp_path: Path) -> None:
    html_path = tmp_path / "meter.htm"
    html_path.write_text(
        """<!DOCTYPE html SYSTEM "https://example.invalid/evil.dtd">
<html>
<head><script>alert(1)</script><style>body{color:red;}</style></head>
<body>
  <h1>Coil</h1>
  <table>
    <caption>Input Registers (FC04)</caption>
    <thead>
      <tr>
        <th rowspan="2">Address</th>
        <th colspan="2">Signal Info</th>
        <th rowspan="2">Unit</th>
      </tr>
      <tr>
        <th>Name</th>
        <th>Data Type</th>
      </tr>
    </thead>
    <tbody>
      <tr><td>100</td><td>Phase A Voltage<sup>1</sup></td><td>U16</td><td>V</td></tr>
      <tr><td>101</td><td>Phase B Voltage</td><td>U16</td><td>V</td></tr>
    </tbody>
    <tfoot><tr><td colspan="4">1) Multiply by 0.1</td></tr></tfoot>
  </table>

  <h2>Holding</h2>
  <table>
    <tr><th>Address</th><th>Name</th><th>Type</th><th>Category</th></tr>
    <tr><td>200</td><td>Setpoint A</td><td>U16</td><td rowspan="2">Control</td></tr>
    <tr><td>201</td><td>Setpoint B</td><td>U16</td></tr>
  </table>
</body>
</html>
""",
        encoding="utf-8",
    )

    ext = Extractor()
    mapped = list(ext.map_and_clean(ext.extract_file(html_path)))
    assert len(mapped) == 4
    assert [(r["Address"], r["RegisterType"], r["Type"]) for r in mapped] == [
        ("100", "Input Register", "U16"),
        ("101", "Input Register", "U16"),
        ("200", "Holding Register", "U16"),
        ("201", "Holding Register", "U16"),
    ]
    assert mapped[0]["Name"] == "Phase A Voltage"
    assert float(mapped[0]["Factor"]) == pytest.approx(0.1)


def test_html_bounds_hostile_colspan(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    # 1. Hostile colspan / rowspan exceeding _MAX_COLSPAN (64) / _MAX_ROWSPAN (256)
    html_colspan = tmp_path / "huge_colspan.html"
    html_colspan.write_text(
        "<table><tr><th>Address</th><th>Name</th></tr>"
        '<tr><td colspan="1000">1</td><td>Explode</td></tr></table>',
        encoding="utf-8",
    )
    with pytest.raises(ExtractionError, match="exceeds maximum allowed span"):
        list(Extractor().extract_file(html_colspan))

    html_rowspan = tmp_path / "huge_rowspan.html"
    html_rowspan.write_text(
        "<table><tr><th>Address</th><th>Name</th></tr>"
        '<tr><td rowspan="300">1</td><td>Explode</td></tr></table>',
        encoding="utf-8",
    )
    with pytest.raises(ExtractionError, match="exceeds maximum allowed span"):
        list(Extractor().extract_file(html_rowspan))

    # 2. Many valid small cells exceeding MAX_EXCEL_SHEET_CELLS
    rows_html = "".join(
        f"<tr><td>{40000 + i}</td><td>Reg {i}</td><td>U16</td></tr>" for i in range(25)
    )
    html_cells = tmp_path / "many_cells.html"
    html_cells.write_text(
        f"<table><tr><th>Address</th><th>Name</th><th>Type</th></tr>{rows_html}</table>",
        encoding="utf-8",
    )
    monkeypatch.setattr("DefFileGenerator.extractors.html.MAX_EXCEL_SHEET_CELLS", 50)
    with pytest.raises(ExtractionError, match="maximum cell limit"):
        list(Extractor().extract_file(html_cells))


def test_html_nested_table_isolation_preserves_outer_rows_and_cells(tmp_path: Path) -> None:
    html_path = tmp_path / "nested.html"
    html_path.write_text(
        """<html><body>
  <table>
    <caption>Holding Registers</caption>
    <tr><th>Address</th><th>Name</th><th>Type</th></tr>
    <tr><td>40001</td><td>Before Nested</td><td>U16</td></tr>
    <tr>
      <td>40002</td>
      <td>
        Inline
        <table><tr><td>Wrapper</td><td>Note</td></tr></table>
        Value
      </td>
      <td>U16</td>
    </tr>
    <tr>
      <td>40003</td>
      <td>
        Outer Cell
        <table>
          <caption>Input Registers</caption>
          <tr><th>Address</th><th>Name</th><th>Type</th></tr>
          <tr><td>30001</td><td>Inner A</td><td>U16</td></tr>
          <tr><td>30002</td><td>Inner B</td><td>U16</td></tr>
        </table>
      </td>
      <td>U16</td>
    </tr>
    <tr><td>40004</td><td>After Nested</td><td>U16</td></tr>
  </table>
</body></html>
""",
        encoding="utf-8",
    )

    mapped = list(Extractor().map_and_clean(Extractor().extract_file(html_path)))
    assert [(r["Address"], r["RegisterType"], r["Name"]) for r in mapped] == [
        ("30001", "Input Register", "Inner A"),
        ("30002", "Input Register", "Inner B"),
        ("40001", "Holding Register", "Before Nested"),
        ("40002", "Holding Register", "Inline Wrapper Note Value"),
        ("40003", "Holding Register", "Outer Cell"),
        ("40004", "Holding Register", "After Nested"),
    ]


def test_html_optional_end_tags_and_unclosed_elements_preserved(tmp_path: Path) -> None:
    # 1. HTML5 omitted </th>, </td>, </tr>
    html1 = tmp_path / "html5_optional.html"
    html1.write_text(
        "<table>\n"
        "  <tr><th>Address<th>Name<th>Type\n"
        "  <tr><td>40001<td>Voltage<td>U16\n"
        "  <tr><td>40002<td>Current<td>U16\n"
        "</table>",
        encoding="utf-8",
    )
    mapped1 = list(Extractor().map_and_clean(Extractor().extract_file(html1)))
    assert [(r["Address"], r["Name"], r["Type"]) for r in mapped1] == [
        ("40001", "Voltage", "U16"),
        ("40002", "Current", "U16"),
    ]

    # 2. Mixed omitted </td> before <td> and </tr>
    html2 = tmp_path / "html5_mixed.html"
    html2.write_text(
        "<table><tr><th>Address</th><th>Name</th><th>Type</th></tr>"
        "<tr><td>40001</td><td>Voltage<td>U16</tr>"
        "<tr><td>40002</td><td>Current</td><td>U16</td></tr></table>",
        encoding="utf-8",
    )
    mapped2 = list(Extractor().map_and_clean(Extractor().extract_file(html2)))
    assert [(r["Address"], r["Name"], r["Type"]) for r in mapped2] == [
        ("40001", "Voltage", "U16"),
        ("40002", "Current", "U16"),
    ]

    # 3. Omitted </thead>, </tr>, </td>, and </table> at EOF
    html3 = tmp_path / "html5_eof.html"
    html3.write_text(
        "<table><thead><tr><th>Address<th>Name<th>Type"
        "<tbody><tr><td>40001<td>Voltage<td>U16"
        "<tr><td>40002<td>Current<td>U16",
        encoding="utf-8",
    )
    mapped3 = list(Extractor().map_and_clean(Extractor().extract_file(html3)))
    assert [(r["Address"], r["Name"], r["Type"]) for r in mapped3] == [
        ("40001", "Voltage", "U16"),
        ("40002", "Current", "U16"),
    ]


def test_html_bounds_sparse_rectangular_grid_exceeds_cell_limit(tmp_path: Path) -> None:
    # 255 * colspan=64 = 16,320 cols (<= MAX_HEADER_COLUMNS=16,384) * 201 rows = 3,280,320 > MAX_EXCEL_SHEET_CELLS
    header_cells = "".join('<td colspan="64">H</td>' for _ in range(255))
    small_rows = "".join("<tr><td>1</td><td>A</td></tr>" for _ in range(200))
    html_sparse = tmp_path / "sparse_grid.html"
    html_sparse.write_text(f"<table><tr>{header_cells}</tr>{small_rows}</table>", encoding="utf-8")
    with pytest.raises(ExtractionError, match="maximum cell limit"):
        list(Extractor().extract_file(html_sparse))


# ---------------------------------------------------------------------------
# 4. DOCX (.docx)
# ---------------------------------------------------------------------------


def test_docx_gridspan_vmerge_heading_fc_and_footnotes(tmp_path: Path) -> None:
    body = """
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Input Registers (FC04)</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Address</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Signal</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Unit</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Address</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Name</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Type</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Unit</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>300</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Grid Voltage</w:t><w:footnoteReference w:id="1"/></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>U16</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>V</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>301</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Grid Current</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
      <w:r><w:t>Coils</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Address</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Name</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Type</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Relay Enable</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>BITS</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    """
    footnotes_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:footnote w:id="1"><w:p><w:r><w:t>Scale: 0.1; Offset: -5</w:t></w:r></w:p></w:footnote>'
        "</w:footnotes>"
    )
    docx_path = tmp_path / "manual.docx"
    docx_path.write_bytes(_build_minimal_docx(body, footnotes_xml=footnotes_xml))

    ext = Extractor()
    mapped = list(ext.map_and_clean(ext.extract_file(docx_path)))
    assert [(r["Address"], r["RegisterType"], r["Type"]) for r in mapped] == [
        ("300", "Input Register", "U16"),
        ("301", "Input Register", "U16"),
        ("1_0_16", "Coil", "BITS"),
    ]
    assert mapped[0]["Name"] == "Grid Voltage"
    assert float(mapped[0]["Factor"]) == pytest.approx(0.1)
    assert float(mapped[0]["Offset"]) == pytest.approx(-5.0)


def test_docx_security_guards_zipslip_xxe_and_bomb(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    # 1. ZipSlip rejection
    slip_docx = tmp_path / "zipslip.docx"
    slip_docx.write_bytes(
        _build_minimal_docx(
            "<w:p><w:r><w:t>Ok</w:t></w:r></w:p>", extra_members={"../../evil.txt": b"x"}
        )
    )
    with pytest.raises(ExtractionError, match="ZipSlip"):
        list(Extractor().extract_file(slip_docx))

    # 2. DTD / XXE rejection
    xxe_docx = tmp_path / "xxe.docx"
    with zipfile.ZipFile(xxe_docx, "w") as zf:
        zf.writestr(
            "word/document.xml",
            b'<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY x "y">]><w:document/>',
        )
    with pytest.raises(ExtractionError, match="Invalid OOXML XML"):
        list(Extractor().extract_file(xxe_docx))

    # 3. Archive member size bomb guard
    bomb_docx = tmp_path / "bomb.docx"
    bomb_docx.write_bytes(
        _build_minimal_docx(
            "<w:p><w:r><w:t>Ok</w:t></w:r></w:p>",
            extra_members={"word/media/big.bin": b"A" * 2048},
        )
    )
    monkeypatch.setattr(extractor_mod, "MAX_EXCEL_ARCHIVE_MEMBER_BYTES", 1024)
    with pytest.raises(ExtractionError, match="maximum expanded archive member size"):
        list(Extractor().extract_file(bomb_docx))


# ---------------------------------------------------------------------------
# 5. YAML & SunSpec model_<id>.json
# ---------------------------------------------------------------------------


def test_yaml_banks_safety_and_byte_cap(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    yml_path = tmp_path / "device.yaml"
    yml_path.write_text(
        """
input_registers:
  - address: 100
    name: Bus Voltage
    type: uint16
    gain: 10
    unit: V
holding_registers:
  - address: 200
    name: Active Power Limit
    type: int16
    factor: 0.1
    unit: "%"
    access: RW
""",
        encoding="utf-8",
    )
    mapped = list(Extractor().map_and_clean(Extractor().extract_file(yml_path)))
    assert [(r["Address"], r["RegisterType"], r["Type"]) for r in mapped] == [
        ("100", "4", "U16"),
        ("200", "3", "I16"),
    ]
    assert float(mapped[0]["Factor"]) == pytest.approx(0.1)

    # Reject unsafe YAML tags (yaml.safe_load only)
    evil_yml = tmp_path / "evil.yml"
    evil_yml.write_text("!!python/object/apply:os.system ['echo pwned']\n", encoding="utf-8")
    with pytest.raises(ExtractionError, match="YAML parsing failed"):
        list(Extractor().extract_file(evil_yml))

    # Enforce MAX_DOCUMENT_INPUT_BYTES
    monkeypatch.setattr(extractor_mod, "MAX_DOCUMENT_INPUT_BYTES", 32)
    with pytest.raises(ExtractionError, match="maximum input size"):
        list(Extractor().extract_file(yml_path))


def test_sunspec_model_json_groups_sunssf_bitfields_and_enums(tmp_path: Path) -> None:
    model_json = tmp_path / "model_101.json"
    payload = {
        "id": 101,
        "base_address": 40070,
        "group": {
            "name": "inverter",
            "type": "group",
            "points": [
                {"name": "ID", "type": "uint16", "size": 1, "label": "Model ID"},
                {"name": "L", "type": "uint16", "size": 1, "label": "Model Length"},
                {
                    "name": "A",
                    "type": "uint16",
                    "size": 1,
                    "sf": "A_SF",
                    "units": "A",
                    "label": "AC Current",
                },
                {"name": "A_SF", "type": "sunssf", "size": 1, "label": "Current Scale Factor"},
                {"name": "Pad", "type": "pad", "size": 1, "label": "Alignment Pad"},
                {
                    "name": "St",
                    "type": "enum16",
                    "size": 1,
                    "label": "Operating State",
                    "symbols": [
                        {"name": "OFF", "value": 1},
                        {"name": "MPPT", "value": 4},
                    ],
                },
                {
                    "name": "Evt1",
                    "type": "bitfield32",
                    "size": 2,
                    "label": "Event Bitfield",
                    "symbols": [
                        {"name": "GROUND_FAULT", "value": 0},
                        {"name": "DC_OVER_VOLT", "value": 1},
                    ],
                },
            ],
            "groups": [
                {
                    "name": "module",
                    "type": "group",
                    "count": 2,
                    "points": [
                        {
                            "name": "DCA",
                            "type": "uint16",
                            "size": 1,
                            "sf": "A_SF",
                            "units": "A",
                            "label": "String Current",
                        },
                    ],
                }
            ],
        },
    }
    model_json.write_text(json.dumps(payload), encoding="utf-8")

    ext = Extractor()
    mapped = list(ext.map_and_clean(ext.extract_file(model_json)))
    # Pad at 40074 is skipped while cursor advances to 40075 for St.
    assert [(r["Address"], r["Symbol"], r["Type"]) for r in mapped] == [
        ("40070", "ID", "U16"),
        ("40071", "L", "U16"),
        ("40072", "A", "U16"),
        ("40073", "A_SF", "I16"),
        ("40075", "St", "U16"),
        ("40076", "Evt1", "U32"),
        ("40078", "DCA_1", "U16"),
        ("40079", "DCA_2", "U16"),
    ]
    ac_row = mapped[2]
    assert ac_row["scale_factor_ref"] == "A_SF"
    assert ac_row["scale_factor_address"] == "40073"
    assert mapped[3]["is_scale_factor"] is True
    assert mapped[4]["enum_values"] == [
        {"value": 1, "name": "OFF", "label": "OFF"},
        {"value": 4, "name": "MPPT", "label": "MPPT"},
    ]
    assert [b["name"] for b in mapped[5]["bit_allocations"]] == ["GROUND_FAULT", "DC_OVER_VOLT"]
    assert mapped[6]["sunspec_repeating_group"] == "module"
    assert mapped[7]["scale_factor_ref"] == "A_SF"
    assert mapped[7]["scale_factor_address"] == "40073"


def test_structured_rejects_non_string_keys_and_sunspec_hostile_scalar_types(
    tmp_path: Path,
) -> None:
    # 1. Hostile non-string keys in YAML root mapping and nested register dicts
    for idx, yaml_text in enumerate(
        [
            "123:\n  - address: 100\n    name: Bad\n",
            "true:\n  - address: 100\n    name: Bad\n",
            "holding_registers:\n  - 123: 100\n    name: Bad\n",
            "holding_registers:\n  - true: 100\n    name: Bad\n",
            "registers:\n  - 99: 100\n    name: Bad\n",
        ]
    ):
        yml_path = tmp_path / f"non_str_key_{idx}.yaml"
        yml_path.write_text(yaml_text, encoding="utf-8")
        with pytest.raises(ExtractionError, match="string"):
            list(Extractor().extract_file(yml_path))

    # Hostile non-string keys in SunSpec model, group, point, and symbol dicts
    for bad_sunspec in (
        {123: "bad", "id": 101, "group": {"points": []}},
        {"id": 101, "group": {True: "bad", "points": []}},
        {"id": 101, "group": {"points": [{123: "bad", "name": "A", "type": "uint16"}]}},
        {
            "id": 101,
            "group": {
                "points": [
                    {
                        "name": "St",
                        "type": "enum16",
                        "symbols": [{123: "bad", "name": "OFF", "value": 1}],
                    }
                ]
            },
        },
    ):
        with pytest.raises(ExtractionError, match="string"):
            extract_sunspec_model_dict(bad_sunspec)

    # 2. Hostile boolean, non-integral float, and invalid string values for
    #    id, base_address, size, address, offset, and sf in SunSpec models
    def _base_model() -> dict[str, Any]:
        return {
            "id": 101,
            "base_address": 40000,
            "group": {
                "name": "inverter",
                "points": [
                    {"name": "A", "type": "uint16", "size": 1},
                ],
            },
        }

    # id: bool / float / invalid str
    for bad_id in (True, False, 101.5, float("nan"), "not_an_int", ""):
        payload = _base_model()
        payload["id"] = bad_id
        with pytest.raises(ExtractionError):
            extract_sunspec_model_dict(payload)

    # base_address: bool / float / invalid str
    for bad_base in (True, 40000.25, float("inf"), "bad_base", ""):
        payload = _base_model()
        payload["base_address"] = bad_base
        with pytest.raises(ExtractionError):
            extract_sunspec_model_dict(payload)

    # size: bool / float / invalid str
    for bad_size in (True, 1.5, "two", ""):
        payload = _base_model()
        payload["group"]["points"][0]["size"] = bad_size
        with pytest.raises(ExtractionError):
            extract_sunspec_model_dict(payload)

    # address: bool / float / invalid str
    for bad_addr in (False, 40001.5, "NaN", ""):
        payload = _base_model()
        payload["group"]["points"][0]["address"] = bad_addr
        with pytest.raises(ExtractionError):
            extract_sunspec_model_dict(payload)

    # offset: bool / float / invalid str
    for bad_off in (True, 2.5, "xyz", ""):
        payload = _base_model()
        payload["group"]["points"][0]["offset"] = bad_off
        with pytest.raises(ExtractionError):
            extract_sunspec_model_dict(payload)

    # sf: bool / non-integral float / NaN / non-scalar
    for bad_sf in (True, False, 1.5, 1e30, float("nan"), ["A_SF"]):
        payload = _base_model()
        payload["group"]["points"][0]["sf"] = bad_sf
        with pytest.raises(ExtractionError):
            extract_sunspec_model_dict(payload)


def test_sunspec_rejects_imprecise_floats_negative_addrs_bool_count_and_deep_recursion() -> None:
    # 1. Imprecise float (1e30) and negative model_id/base_address/address/offset
    for bad_model in (
        {"id": 1e30, "base_address": 40000, "group": {"points": []}},
        {"id": -1, "base_address": 40000, "group": {"points": []}},
        {"id": 101, "base_address": -5, "group": {"points": []}},
        {
            "id": 101,
            "base_address": 40000,
            "group": {"points": [{"name": "A", "type": "uint16", "address": -5}]},
        },
        {
            "id": 101,
            "base_address": 40000,
            "group": {"points": [{"name": "A", "type": "uint16", "offset": -1}]},
        },
        {
            "id": 101,
            "base_address": 40000,
            "group": {"points": [{"name": "A", "type": "uint16", "address": 1e30}]},
        },
    ):
        with pytest.raises(ExtractionError):
            extract_sunspec_model_dict(bad_model)

    # 2. Bitfield symbol value: float 1.5 / bool True must raise ExtractionError (never truncate)
    for bad_sym_val in (1.5, True, 1e30):
        with pytest.raises(ExtractionError):
            extract_sunspec_model_dict(
                {
                    "id": 101,
                    "base_address": 40000,
                    "group": {
                        "points": [
                            {
                                "name": "Evt",
                                "type": "bitfield16",
                                "symbols": [{"name": "FAULT", "value": bad_sym_val}],
                            }
                        ]
                    },
                }
            )

    # 3. Subgroup count: False / True / negative / float must raise ExtractionError
    for bad_count in (False, True, -1, 1.5):
        with pytest.raises(ExtractionError):
            extract_sunspec_model_dict(
                {
                    "id": 101,
                    "base_address": 40000,
                    "group": {
                        "points": [],
                        "groups": [
                            {
                                "name": "rep",
                                "type": "group",
                                "count": bad_count,
                                "points": [{"name": "X", "type": "uint16"}],
                            }
                        ],
                    },
                }
            )

    # 4. Deeply nested groups (> 32 levels, e.g. 1100) raise ExtractionError, never RecursionError
    nested: dict[str, Any] = {"name": "leaf", "points": [{"name": "X", "type": "uint16"}]}
    for idx in range(1100):
        nested = {"name": f"g_{idx}", "points": [], "groups": [nested]}
    with pytest.raises(ExtractionError, match="maximum depth"):
        extract_sunspec_model_dict({"id": 101, "base_address": 40000, "group": nested})


# ---------------------------------------------------------------------------
# 6. Table Intelligence: PDF Stitching, Merged/Footnote Excel, Bitfields, sunssf
# ---------------------------------------------------------------------------


def test_multipage_pdf_split_table_stitching_respects_fc_transitions(tmp_path: Path) -> None:
    pdf_bytes = _build_pdf_with_tables_and_text(
        [
            {
                "heading": "Function Code 04 - Input Registers",
                "rows": [
                    ("Address", "Name", "Type", "Unit"),
                    ("30001", "Grid Voltage 1)", "U16", "V"),
                ],
                "notes": ["1) Scale: 0.1"],
            },
            {
                "heading": None,
                "rows": [
                    ("30002", "Grid Current", "U16", "A"),
                ],
            },
            {
                "heading": "Function Code 03 - Holding Registers",
                "rows": [
                    ("40001", "Active Power Limit", "U16", "%"),
                ],
            },
        ]
    )
    pdf_path = tmp_path / "stitched.pdf"
    pdf_path.write_bytes(pdf_bytes)

    mapped = list(Extractor().map_and_clean(Extractor().extract_file(pdf_path)))
    assert [(r["Address"], r["RegisterType"], r["Type"]) for r in mapped] == [
        ("30001", "Input Register", "U16"),
        ("30002", "Input Register", "U16"),
        ("40001", "Holding Register", "U16"),
    ]
    assert float(mapped[0]["Factor"]) == pytest.approx(0.1)


def test_excel_merged_fc_banner_and_footnotes(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Modbus Map"
    ws.append(["Function Code 04 - Input Registers", None, None, None])
    ws.merge_cells("A1:D1")
    ws.append(["Address", "Name", "Type", "Unit"])
    ws.append([100, "DC Voltage *1", "U16", "V"])
    ws.append(["Function Code 03 - Holding Registers", None, None, None])
    ws.merge_cells("A4:D4")
    ws.append([200, "Temp Setpoint 2)", "I16", "C"])
    ws.append(["*1: Gain = 10", None, None, None])
    ws.append(["2) Scale: 0.1; Offset: -40", None, None, None])

    xlsx_path = tmp_path / "merged_footnotes.xlsx"
    wb.save(xlsx_path)

    mapped = list(Extractor().map_and_clean(Extractor().extract_file(xlsx_path)))
    assert [(r["Address"], r["RegisterType"], r["Name"]) for r in mapped] == [
        ("100", "Input Register", "DC Voltage"),
        ("200", "Holding Register", "Temp Setpoint"),
    ]
    assert float(mapped[0]["Factor"]) == pytest.approx(0.1)
    assert float(mapped[1]["Factor"]) == pytest.approx(0.1)
    assert float(mapped[1]["Offset"]) == pytest.approx(-40.0)


def test_bitfield_and_enum_subtables_never_drop_parent_register() -> None:
    # 1. Inline bitfield sub-rows + standalone enum sub-table
    tables = [
        [
            {"Address": "40010", "Name": "Fault Word", "Type": "BITFIELD16"},
            {"Address": "", "Name": "Bit 0: Overvoltage"},
            {"Address": "", "Name": "0x0002: Undervoltage"},
            {"Address": "", "Name": "Bits 4..7: Fault Group"},
            {"Address": "40011", "Name": "Operating Mode", "Type": "enum16"},
        ],
        [
            {"Value": "0", "Meaning": "Standby"},
            {"Value": "1", "Meaning": "Running"},
        ],
    ]
    mapped_meta = list(Extractor().map_and_clean(tables))
    assert [r["Address"] for r in mapped_meta] == ["40010", "40011"]
    assert [
        (b["start_bit"], b["bit_length"], b["name"]) for b in mapped_meta[0]["bit_allocations"]
    ] == [
        (0, 1, "Overvoltage"),
        (1, 1, "Undervoltage"),
        (4, 4, "Fault Group"),
    ]
    assert mapped_meta[1]["enum_values"] == [
        {"value": "0", "name": "Standby"},
        {"value": "1", "name": "Running"},
    ]

    # 2. expand_bitfields=True emits BITS child rows alongside parent
    mapped_expanded = list(Extractor().map_and_clean(tables, expand_bitfields=True))
    assert [(r["Address"], r["Type"]) for r in mapped_expanded] == [
        ("40010", "U16"),
        ("40010_0_1", "BITS"),
        ("40010_1_1", "BITS"),
        ("40010_4_4", "BITS"),
        ("40011", "U16"),
    ]

    # 3. Direct Address + StartBit hex mask row
    direct_bits = [
        [{"Address": "40020", "StartBit": "0x000F", "Name": "Low Nibble", "Type": "U16"}]
    ]
    mapped_direct = list(Extractor().map_and_clean(direct_bits))
    assert [(r["Address"], r["Type"]) for r in mapped_direct] == [("40020_0_4", "BITS")]


def test_dynamic_sunssf_linking_in_tabular_input() -> None:
    table = [
        {"Address": "40001", "Name": "Active Power", "Type": "I16", "SF": "W_SF", "Unit": "W"},
        {"Address": "40002", "Name": "W_SF", "Type": "sunssf", "SF": ""},
    ]
    mapped = list(Extractor().map_and_clean([table], address_offset=10))
    assert mapped[0]["Address"] == "40011"
    assert mapped[0]["scale_factor_ref"] == "W_SF"
    assert mapped[0]["scale_factor_address"] == "40012"
    assert mapped[1]["Address"] == "40012"
    assert mapped[1]["is_scale_factor"] is True

    # Invalid ScaleFactor tokens must still raise ExtractionError
    with pytest.raises(ExtractionError, match="ScaleFactor"):
        list(Extractor().map_and_clean([[{"Address": "1", "Name": "Bad", "ScaleFactor": "oops"}]]))


def test_stage4_fuzzy_does_not_misclassify_offset_as_startbit() -> None:
    table = [
        {
            "Address": "8192",
            "Name": "Line voltage Uab",
            "Type": "F32",
            "Offset": "0",
            "offset": "0",
            "Factor": "0.1",
            "Unit": "V",
        }
    ]
    mapped = list(Extractor().map_and_clean([table]))
    assert len(mapped) == 1
    assert mapped[0]["Address"] == "8192"
    assert mapped[0]["Type"] == "F32"


def test_late_sunssf_beyond_initial_lookahead_with_address_offset() -> None:
    # Build > 60 rows before the sunssf register so lookahead extension beyond
    # the initial 50-row buffer is required, and apply a non-zero address_offset.
    table: list[dict[str, Any]] = [
        {
            "Address": str(40000 + idx),
            "Name": f"Metric_{idx}",
            "Type": "U16",
            "SF": "LATE_SF" if idx in (0, 62) else "",
            "Unit": "W",
        }
        for idx in range(65)
    ]
    table.append({"Address": "40099", "Name": "LATE_SF", "Type": "sunssf", "SF": ""})

    mapped = list(Extractor().map_and_clean([table], address_offset=100))
    assert len(mapped) == 66
    assert mapped[0]["Address"] == "40100"
    assert mapped[0]["scale_factor_ref"] == "LATE_SF"
    assert mapped[0]["scale_factor_address"] == "40199"
    assert mapped[62]["Address"] == "40162"
    assert mapped[62]["scale_factor_ref"] == "LATE_SF"
    assert mapped[62]["scale_factor_address"] == "40199"
    assert mapped[65]["Address"] == "40199"
    assert mapped[65]["is_scale_factor"] is True


# ---------------------------------------------------------------------------
# 7. OCR Adapter & Scanned PDF Gate
# ---------------------------------------------------------------------------


def test_scanned_pdf_emits_error_code_when_ocr_disabled_and_marks_rows_with_mock_ocr(
    tmp_path: Path,
) -> None:
    spec = get_error_code_spec("E_PDF_SCANNED_OCR_REQUIRED")
    assert spec is not None
    assert spec.severity == "ERROR"

    scanned_pdf = tmp_path / "scanned.pdf"
    scanned_pdf.write_bytes(_build_scanned_empty_pdf())

    # 1. OCR disabled -> must raise ExtractionError with E_PDF_SCANNED_OCR_REQUIRED (never empty silent success)
    ext = Extractor()
    ext.diagnostics = []
    with pytest.raises(ExtractionError, match="E_PDF_SCANNED_OCR_REQUIRED") as exc_info:
        list(ext.extract_file(scanned_pdf))
    assert exc_info.value.code == "E_PDF_SCANNED_OCR_REQUIRED"
    assert any(d["code"] == "E_PDF_SCANNED_OCR_REQUIRED" for d in ext.diagnostics)

    # 2. Optional OCR libs are never imported eagerly
    assert "pytesseract" not in sys.modules
    assert "rapidocr_onnxruntime" not in sys.modules
    assert isinstance(RapidOCRBackend().is_available(), bool)
    assert isinstance(PytesseractOCRBackend().is_available(), bool)

    # 3. Registered mock OCRBackend runs when enable_ocr=True and marks every row REVIEW_REQUIRED
    class _MockOCRBackend:
        name = "mock_ocr"

        def is_available(self) -> bool:
            return True

        def extract_ocr_tables(
            self, pdf_bytes: bytes, pages: Sequence[int] | None = None
        ) -> list[OCRTableResult]:
            assert pdf_bytes.startswith(b"%PDF")
            assert pages == [1]
            return [
                OCRTableResult(
                    page_number=1,
                    headers=["Address", "Name", "Type", "Unit"],
                    rows=[["40001", "Grid Voltage", "U16", "V"]],
                    confidence=0.81,
                )
            ]

    register_ocr_backend("mock_ocr", _MockOCRBackend())
    try:
        raw_tables = ext.extract_file(scanned_pdf, enable_ocr=True)
        cleaned = list(ext.map_and_clean(raw_tables))
        assert len(cleaned) == 1
        assert cleaned[0]["Address"] == "40001"
        assert cleaned[0]["is_ocr"] is True
        assert cleaned[0]["needs_review"] is True
        assert cleaned[0]["disposition"] == "REVIEW_REQUIRED"
    finally:
        unregister_ocr_backend("mock_ocr")


def test_register_ocr_backend_accepts_class_and_instantiates(tmp_path: Path) -> None:
    class _CustomClassOCRBackend:
        name = "custom_class_ocr"

        def __init__(self) -> None:
            self.initialized = True

        def is_available(self) -> bool:
            return self.initialized

        def extract_ocr_tables(
            self, pdf_bytes: bytes, pages: Sequence[int] | None = None
        ) -> list[OCRTableResult]:
            assert pdf_bytes.startswith(b"%PDF")
            assert pages == [1]
            return [
                OCRTableResult(
                    page_number=1,
                    headers=["Address", "Name", "Type", "Unit"],
                    rows=[["40010", "Frequency", "U16", "Hz"]],
                    confidence=0.90,
                )
            ]

    register_ocr_backend("custom_class_ocr", _CustomClassOCRBackend)
    try:
        resolved = get_ocr_backend("custom_class_ocr")
        assert isinstance(resolved, _CustomClassOCRBackend)
        assert resolved.initialized is True

        scanned_pdf = tmp_path / "scanned_cls.pdf"
        scanned_pdf.write_bytes(_build_scanned_empty_pdf())
        ext = Extractor()
        cleaned = list(ext.map_and_clean(ext.extract_file(scanned_pdf, enable_ocr=True)))
        assert len(cleaned) == 1
        assert cleaned[0]["Address"] == "40010"
        assert cleaned[0]["Name"] == "Frequency"
        assert cleaned[0]["is_ocr"] is True
        assert cleaned[0]["disposition"] == "REVIEW_REQUIRED"
    finally:
        unregister_ocr_backend("custom_class_ocr")


def test_ocr_confidence_zero_preserved_and_invalid_rejected() -> None:
    res_rows = ocr_tables_to_row_dicts(
        [
            OCRTableResult(
                page_number=1,
                headers=["Address", "Name", "Type"],
                rows=[["40001", "Voltage", "U16"]],
                confidence=0.0,
            ),
            {
                "page_number": 2,
                "headers": ["Address", "Name", "Type"],
                "rows": [["40002", "Current", "U16"]],
                "confidence": 0.0,
            },
            {
                "headers": ["Address", "Name", "Type"],
                "rows": [["40003", "Power", "U16"]],
            },
        ]
    )
    assert res_rows[0][0]["ocr_confidence"] == 0.0
    assert res_rows[1][0]["ocr_confidence"] == 0.0
    assert res_rows[2][0]["ocr_confidence"] == pytest.approx(0.75)

    for bad_conf in (True, -0.1, float("nan")):
        with pytest.raises(ExtractionError):
            ocr_tables_to_row_dicts(
                [
                    {
                        "headers": ["Address", "Name", "Type"],
                        "rows": [["40001", "Voltage", "U16"]],
                        "confidence": bad_conf,
                    }
                ]
            )
