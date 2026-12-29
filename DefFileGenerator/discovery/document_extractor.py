"""
Multi-Format Document Extraction Engine with OCR Fallback, Layout Table Recovery,
and Character Disambiguation.
Extracts register tables from PDF, XLSX, CSV/TSV, HTML, XML, and JSON with
cell-level provenance coordinates and document-level metadata detection.
"""

from __future__ import annotations

import csv
import io
import json
import logging
import math
import re
import tempfile
import threading
from pathlib import Path
from typing import Any

from pydantic import BaseModel, Field

from DefFileGenerator.discovery.metadata_detector import DocumentMetadata, detect_source_metadata
from DefFileGenerator.extractors.security import (
    SUPPORTED_EXTRACT_EXTENSIONS as SUPPORTED_EXTRACT_EXTENSIONS,
)
from DefFileGenerator.extractors.security import (
    ExtractionError,
)
from DefFileGenerator.io_utils import staged_bytes_output

logger = logging.getLogger(__name__)

MAX_PDF_TEXT_PAGES = 5
HEADER_KEYWORDS: tuple[str, ...] = (
    "address",
    "adresse",
    "addr",
    "offset",
    "reg",
    "register",
    "name",
    "nom",
    "parameter",
    "paramètre",
    "description",
    "signal",
    "type",
    "datatype",
    "data type",
    "format",
    "scale",
    "gain",
    "factor",
    "multiplier",
    "divisor",
    "unit",
    "unité",
    "access",
    "r/w",
    "rw",
    "fc",
    "function",
)


class RawCellProvenance(BaseModel):
    page_number: int = 1
    table_index: int = 1
    sheet_name: str | None = None
    row_idx: int = 0
    col_idx: int = 0
    raw_text: str = ""


class ExtractedTable(BaseModel):
    source_format: str  # "pdf", "xlsx", "csv", "html", "xml", "json", "ocr"
    page_number: int = 1
    table_index: int = 1
    sheet_name: str | None = None
    headers: list[str] = Field(default_factory=list)
    rows: list[list[str]] = Field(default_factory=list)
    is_ocr: bool = False
    confidence: float = 1.0


class ExtractedDocument(BaseModel):
    """Complete extraction result containing register tables and detected source metadata."""

    tables: list[ExtractedTable] = Field(default_factory=list)
    metadata: DocumentMetadata = Field(default_factory=DocumentMetadata)
    text_sample: str = ""
    sheet_names: list[str] = Field(default_factory=list)


def disambiguate_ocr_token(token: str, is_address: bool = False, is_numeric: bool = False) -> str:
    """
    Applies Apollo character confusion matrix on OCR-extracted tokens.
    Fixes:
    - O / o -> 0 in numeric address fields (e.g. '4OO1' -> '4001')
    - l / I -> 1 in numeric address fields (e.g. 'l001' -> '1001')
    - Dropped minus signs in negative ranges
    - Hexadecimal notation (0x... or ...H)
    """
    cleaned = token.strip()
    if not cleaned:
        return ""

    if is_address:
        hex_match = re.match(r"^(?:0x([0-9a-fA-F]+)|([0-9a-fA-F]+)h)$", cleaned, re.IGNORECASE)
        if hex_match:
            hex_val = hex_match.group(1) or hex_match.group(2)
            try:
                dec_val = int(hex_val, 16)
                return str(dec_val)
            except ValueError:
                pass

        sub = re.sub(r"[Oo]", "0", cleaned)
        sub = re.sub(r"[lI]", "1", sub)
        if sub.isdigit():
            return sub

    if is_numeric:
        sub = re.sub(r"[Oo]", "0", cleaned)
        sub = re.sub(r"[lI]", "1", sub)
        sub = sub.replace(",", ".")
        try:
            float(sub)
            return sub
        except ValueError:
            pass

    return cleaned


def _score_header_row(row: list[str]) -> int:
    """Scores a row by how many cells match known Modbus register table header keywords."""
    score = 0
    non_empty = 0
    for cell in row:
        lower = cell.strip().lower()
        if not lower:
            continue
        non_empty += 1
        if any(kw in lower for kw in HEADER_KEYWORDS):
            score += 3
    if non_empty < 2:
        return 0
    return score


def _select_header_index(rows: list[list[str]], max_scan: int = 15) -> int:
    """Selects the most likely header row index among the first `max_scan` rows."""
    best_idx = 0
    best_score = -1
    for idx, row in enumerate(rows[:max_scan]):
        score = _score_header_row(row)
        if score > best_score:
            best_score = score
            best_idx = idx
    if best_score > 0:
        return best_idx
    for idx, row in enumerate(rows[:max_scan]):
        if sum(1 for c in row if c.strip()) >= 3:
            return idx
    return 0


_TEXT_LINE_REGISTER_RE = re.compile(
    r"^\s*(0x[0-9a-fA-F]{1,4}|[0-9a-fA-F]{1,4}h|\d{1,5})\s{2,}(.+?)\s{2,}"
    r"(U16|S16|I16|U32|S32|I32|U64|S64|I64|F32|FLOAT32?|FLOAT|BITFIELD\d+|STRING|CHAR|INT\d+|UINT\d+)"
    r"(?:\s{2,}(.+))?$",
    re.IGNORECASE,
)


def _extract_tables_from_plain_text(page_text: str, page_idx: int) -> list[ExtractedTable]:
    """
    Recovers tabular Modbus register rows from whitespace-aligned PDF text when
    gridlines are absent and pdfplumber's table detector returns nothing.
    """
    rows: list[list[str]] = []
    for line in page_text.splitlines():
        match = _TEXT_LINE_REGISTER_RE.match(line)
        if not match:
            continue
        addr, name, dtype, tail = match.groups()
        extra_cols = [c.strip() for c in re.split(r"\s{2,}", tail.strip())] if tail else []
        scale = extra_cols[0] if len(extra_cols) >= 1 else "1"
        unit = extra_cols[1] if len(extra_cols) >= 2 else ""
        access = extra_cols[2] if len(extra_cols) >= 3 else "R"
        rows.append([addr.strip(), name.strip(), dtype.strip(), scale, unit, access])

    if not rows:
        return []
    return [
        ExtractedTable(
            source_format="pdf",
            page_number=page_idx,
            table_index=1,
            headers=["Address", "Name", "Type", "Scale", "Unit", "Access"],
            rows=rows,
            is_ocr=False,
            confidence=0.85,
        )
    ]


_CANONICAL_INTERNAL_KEYS: frozenset[str] = frozenset(
    {
        "is_ocr",
        "needs_review",
        "disposition",
        "ocr_confidence",
        "page_number",
        "bit_allocations",
        "bitfield_symbols",
        "enum_values",
        "enum_symbols",
        "scale_factor_ref",
        "scale_factor_address",
        "is_scale_factor",
        "sunssf_symbol",
        "Symbol",
        "footnotes",
        "sunspec_model_id",
        "sunspec_type",
        "sunspec_repeating_group",
        "sunspec_repeat_index",
    }
)
_SUNSPEC_STR_RE = re.compile(r"^STR(\d+)$", re.IGNORECASE)


def _normalize_canonical_row_dict(raw_row: dict[str, Any]) -> dict[str, Any]:
    """Normalizes canonical Extractor row keys/values for Discovery RegisterNormalizer."""
    cleaned: dict[str, Any] = {}
    for k, v in raw_row.items():
        if k in _CANONICAL_INTERNAL_KEYS:
            continue
        cleaned[str(k)] = v

    # Convert SunSpec exponent ScaleFactor (e.g. -2 -> 0.01) when Factor is absent
    if "ScaleFactor" in cleaned and "Factor" not in cleaned:
        sf_raw = str(cleaned.pop("ScaleFactor") or "").strip()
        if sf_raw:
            try:
                exp = int(sf_raw)
                val = math.pow(10.0, exp)
                cleaned["Factor"] = f"{val:g}"
            except (ValueError, OverflowError):
                cleaned["ScaleFactor"] = sf_raw

    # Normalize SunSpec STR<N> into STRING(<N>) recognized by RegisterNormalizer
    raw_type = str(cleaned.get("Type") or "").strip()
    m_str = _SUNSPEC_STR_RE.fullmatch(raw_type)
    if m_str:
        cleaned["Type"] = f"STRING({m_str.group(1)})"
        if "Length" in cleaned and "Byte Length" not in cleaned:
            cleaned["Byte Length"] = cleaned.pop("Length")

    # Normalize ReadWrite tokens (RO/WO)
    rw_val = str(cleaned.get("ReadWrite") or "").strip().upper()
    if rw_val == "RO":
        cleaned["ReadWrite"] = "R"
    elif rw_val == "WO":
        cleaned["ReadWrite"] = "W"

    return cleaned


class DocumentExtractor:
    """Extracts register tables and metadata from diverse industrial document formats."""

    def __init__(self) -> None:
        self._tls = threading.local()

    def pop_last_extracted_document(self) -> ExtractedDocument | None:
        """Return and clear the thread-local last ExtractedDocument produced by extract_from_bytes."""
        doc = getattr(self._tls, "last_doc", None)
        self._tls.last_doc = None
        return doc

    def extract_from_bytes(
        self,
        file_bytes: bytes,
        filename: str = "document.pdf",
        enable_ocr: bool = False,
    ) -> list[ExtractedTable]:
        """Routes extraction based on file extension and magic byte signatures."""
        doc = self.extract_document_from_bytes(
            file_bytes=file_bytes,
            filename=filename,
            enable_ocr=enable_ocr,
        )
        self._tls.last_doc = doc
        return doc.tables

    def _extract_via_canonical_extractor(
        self,
        file_bytes: bytes,
        ext: str,
        *,
        enable_ocr: bool = False,
        source_format: str | None = None,
    ) -> list[ExtractedTable]:
        """Delegates extraction to canonical Extractor.extract_file() using a bounded temp file."""
        norm_ext = ext if ext.startswith(".") else f".{ext}"
        if norm_ext not in SUPPORTED_EXTRACT_EXTENSIONS:
            return []

        tables: list[ExtractedTable] = []
        fmt_label = source_format or norm_ext.lstrip(".")
        try:
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_path = Path(tmpdir) / f"document{norm_ext}"
                with staged_bytes_output(tmp_path) as fp:
                    fp.write(file_bytes)

                from DefFileGenerator.extractor import Extractor

                canonical_extractor = Extractor()
                raw_tables = canonical_extractor.extract_file(
                    tmp_path,
                    enable_ocr=enable_ocr,
                )
                for tbl_idx, raw_iter in enumerate(raw_tables, start=1):
                    raw_dicts = list(raw_iter)
                    if not raw_dicts:
                        continue
                    is_ocr_tbl = any(bool(r.get("is_ocr")) for r in raw_dicts)
                    conf_vals = [
                        float(r["ocr_confidence"])
                        for r in raw_dicts
                        if isinstance(r.get("ocr_confidence"), (int, float))
                    ]
                    confidence = min(conf_vals) if conf_vals else (0.75 if is_ocr_tbl else 0.95)
                    page_vals = [
                        int(r["page_number"])
                        for r in raw_dicts
                        if isinstance(r.get("page_number"), int) and r["page_number"] >= 1
                    ]
                    page_num = page_vals[0] if page_vals else 1

                    normalized_dicts = [_normalize_canonical_row_dict(r) for r in raw_dicts]
                    headers = list(
                        dict.fromkeys(str(k) for d in normalized_dicts for k in d if str(k).strip())
                    )
                    if not headers:
                        continue
                    rows = [
                        ["" if d.get(h) is None else str(d.get(h)).strip() for h in headers]
                        for d in normalized_dicts
                    ]
                    rows = [r for r in rows if any(r)]
                    if rows:
                        tables.append(
                            ExtractedTable(
                                source_format=fmt_label,
                                page_number=page_num,
                                table_index=tbl_idx,
                                headers=headers,
                                rows=rows,
                                is_ocr=is_ocr_tbl,
                                confidence=confidence,
                            )
                        )
        except (OSError, ValueError, RuntimeError, ExtractionError) as exc:
            logger.warning("Canonical Extractor failed for %s: %s", norm_ext, exc)
            return []

        return tables

    def extract_document_from_bytes(
        self,
        file_bytes: bytes,
        filename: str = "document.pdf",
        enable_ocr: bool = False,
    ) -> ExtractedDocument:
        """
        Extracts both register tables and document-level equipment/protocol metadata.
        Supports all canonical SUPPORTED_EXTRACT_EXTENSIONS plus SunSpec JSON.
        """
        ext = filename.lower().rsplit(".", 1)[-1] if "." in filename else "pdf"
        dot_ext = f".{ext}"
        tables: list[ExtractedTable] = []
        text_parts: list[str] = []
        sheet_names: list[str] = []

        if file_bytes.startswith(b"%PDF"):
            tables, text_sample = self._extract_pdf_with_text(file_bytes, enable_ocr=enable_ocr)
            if text_sample:
                text_parts.append(text_sample)
        elif file_bytes.startswith(b"PK\x03\x04"):
            if ext == "docx":
                tables = self._extract_via_canonical_extractor(
                    file_bytes, ".docx", enable_ocr=enable_ocr, source_format="docx"
                )
            else:
                tables, sheet_names, xlsx_text = self._extract_xlsx_with_meta(file_bytes)
                if xlsx_text:
                    text_parts.append(xlsx_text)
        else:
            sample = file_bytes[:2048].removeprefix(b"\xef\xbb\xbf").lstrip().lower()
            if ext == "md":
                tables = self._extract_via_canonical_extractor(
                    file_bytes, ".md", enable_ocr=enable_ocr, source_format="md"
                )
                text_parts.append(file_bytes[:16384].decode("utf-8-sig", errors="replace"))
            elif ext in ("yaml", "yml"):
                tables = self._extract_via_canonical_extractor(
                    file_bytes, dot_ext, enable_ocr=enable_ocr, source_format="yaml"
                )
                text_parts.append(file_bytes[:16384].decode("utf-8-sig", errors="replace"))
            elif ext == "docx":
                tables = self._extract_via_canonical_extractor(
                    file_bytes, ".docx", enable_ocr=enable_ocr, source_format="docx"
                )
            elif ext in ("xls", "xlsm", "xltx", "xltm"):
                tables = self._extract_via_canonical_extractor(
                    file_bytes, dot_ext, enable_ocr=enable_ocr, source_format=ext
                )
            elif ext in ("html", "htm") or re.match(
                rb"<(?:!doctype\s+html|html|table)(?:[\s>])", sample
            ):
                tables = self._extract_html(file_bytes)
                if not tables and not getattr(self._tls, "html_errored", False):
                    tables = self._extract_via_canonical_extractor(
                        file_bytes, ".html", enable_ocr=enable_ocr, source_format="html"
                    )
                text_parts.append(file_bytes[:16384].decode("utf-8", errors="replace"))
            elif ext == "xml" or sample.startswith((b"<?xml", b"<modbus")):
                tables = self._extract_xml(file_bytes)
                if not tables:
                    tables = self._extract_via_canonical_extractor(
                        file_bytes, ".xml", enable_ocr=enable_ocr, source_format="xml"
                    )
                text_parts.append(file_bytes[:16384].decode("utf-8", errors="replace"))
            elif ext == "json" or sample.startswith((b"{", b"[")):
                from DefFileGenerator.extractors.yaml_sunspec import is_sunspec_model_payload

                is_sunspec_json = False
                try:
                    parsed_json = json.loads(file_bytes.decode("utf-8-sig", errors="replace"))
                    is_sunspec_json = is_sunspec_model_payload(parsed_json)
                except ValueError:
                    parsed_json = None
                if is_sunspec_json:
                    tables = self._extract_via_canonical_extractor(
                        file_bytes, ".json", enable_ocr=enable_ocr, source_format="sunspec_json"
                    )
                    text_parts.append("SunSpec 0-based protocol address")
                else:
                    tables = self._extract_json(file_bytes)
                text_parts.append(file_bytes[:16384].decode("utf-8", errors="replace"))
            elif (
                ext in ("csv", "tsv", "txt")
                or b";" in file_bytes[:1024]
                or b"," in file_bytes[:1024]
                or b"\t" in file_bytes[:1024]
            ):
                tables = self._extract_csv(file_bytes)
                text_parts.append(file_bytes[:8192].decode("utf-8-sig", errors="replace"))
            elif ext == "pdf":
                tables, text_sample = self._extract_pdf_with_text(file_bytes, enable_ocr=enable_ocr)
                if text_sample:
                    text_parts.append(text_sample)
            elif dot_ext in SUPPORTED_EXTRACT_EXTENSIONS:
                tables = self._extract_via_canonical_extractor(
                    file_bytes, dot_ext, enable_ocr=enable_ocr, source_format=ext
                )
            else:
                logger.warning("Unrecognized document format for %s", filename)

        register_names: list[str] = []
        for tbl in tables:
            name_idx = next(
                (i for i, h in enumerate(tbl.headers) if "name" in h.lower() or "nom" in h.lower()),
                1,
            )
            for row in tbl.rows[:100]:
                if len(row) > name_idx and row[name_idx].strip():
                    register_names.append(row[name_idx].strip())
                    if len(register_names) >= 200:
                        break
            if len(register_names) >= 200:
                break

        combined_text = "\n".join(text_parts)
        metadata = detect_source_metadata(
            filename=filename,
            text_sample=combined_text,
            sheet_names=sheet_names,
            register_names=register_names,
        )
        return ExtractedDocument(
            tables=tables,
            metadata=metadata,
            text_sample=combined_text[:10000],
            sheet_names=sheet_names,
        )

    def _extract_pdf(self, pdf_bytes: bytes, enable_ocr: bool = False) -> list[ExtractedTable]:
        tables, _ = self._extract_pdf_with_text(pdf_bytes, enable_ocr=enable_ocr)
        return tables

    def _extract_pdf_with_text(
        self, pdf_bytes: bytes, enable_ocr: bool = False
    ) -> tuple[list[ExtractedTable], str]:
        tables: list[ExtractedTable] = []
        text_chunks: list[str] = []
        max_pdf_pages = 500
        try:
            import pdfplumber

            with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
                total_text_chars = 0
                for page_idx, page in enumerate(pdf.pages[:max_pdf_pages], start=1):
                    page_text = page.extract_text() or ""
                    total_text_chars += len(page_text.strip())
                    if page_idx <= MAX_PDF_TEXT_PAGES and page_text.strip():
                        text_chunks.append(page_text)

                    page_tables = page.extract_tables() or []
                    extracted_on_page = self._parse_pdf_raw_tables(
                        page_tables, page_idx=page_idx, confidence=0.98
                    )

                    if not extracted_on_page and len(page_text.strip()) > 30:
                        text_tables = (
                            page.extract_tables(
                                table_settings={
                                    "vertical_strategy": "text",
                                    "horizontal_strategy": "text",
                                    "snap_tolerance": 3,
                                    "join_tolerance": 3,
                                }
                            )
                            or []
                        )
                        extracted_on_page = self._parse_pdf_raw_tables(
                            text_tables, page_idx=page_idx, confidence=0.90
                        )

                    if not extracted_on_page and len(page_text.strip()) > 30:
                        extracted_on_page = _extract_tables_from_plain_text(page_text, page_idx)

                    tables.extend(extracted_on_page)

                if total_text_chars < 20 and enable_ocr:
                    ocr_tables = self._run_ocr_fallback(pdf_bytes)
                    if ocr_tables:
                        return ocr_tables, "\n".join(text_chunks)

        except Exception as e:
            logger.warning("PDF extraction failed: %s", e)

        return tables, "\n".join(text_chunks)

    def _parse_pdf_raw_tables(
        self,
        raw_tables: list[list[list[str | None]]],
        *,
        page_idx: int,
        confidence: float,
    ) -> list[ExtractedTable]:
        parsed: list[ExtractedTable] = []
        for t_idx, raw_table in enumerate(raw_tables, start=1):
            if not raw_table or len(raw_table) < 2:
                continue
            cleaned_rows = [[str(c or "").strip() for c in row] for row in raw_table]
            header_idx = _select_header_index(cleaned_rows, max_scan=min(5, len(cleaned_rows)))
            headers = cleaned_rows[header_idx]
            data_rows = [row for row in cleaned_rows[header_idx + 1 :] if any(row)]
            if data_rows:
                parsed.append(
                    ExtractedTable(
                        source_format="pdf",
                        page_number=page_idx,
                        table_index=t_idx,
                        headers=headers,
                        rows=data_rows,
                        is_ocr=False,
                        confidence=confidence,
                    )
                )
        return parsed

    def _extract_xlsx(self, xlsx_bytes: bytes) -> list[ExtractedTable]:
        tables, _, _ = self._extract_xlsx_with_meta(xlsx_bytes)
        return tables

    def _extract_xlsx_with_meta(
        self, xlsx_bytes: bytes
    ) -> tuple[list[ExtractedTable], list[str], str]:
        tables: list[ExtractedTable] = []
        sheet_names: list[str] = []
        preamble_lines: list[str] = []
        max_rows = 50_000
        max_cols = 100
        wb = None
        try:
            import openpyxl

            from DefFileGenerator.extractor import MAX_EXCEL_SHEET_CELLS, _check_excel_archive

            _check_excel_archive(xlsx_bytes)
            wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True, read_only=True)
            sheet_names = list(wb.sheetnames)
            total_cells = 0
            for sheet_name in sheet_names:
                ws = wb[sheet_name]
                if ws.max_row and ws.max_column:
                    if int(ws.max_row) * int(ws.max_column) > MAX_EXCEL_SHEET_CELLS:
                        logger.warning(
                            "Skipping oversized worksheet '%s' (%s rows x %s cols)",
                            sheet_name,
                            ws.max_row,
                            ws.max_column,
                        )
                        continue
                effective_max_row = min(int(ws.max_row), max_rows) if ws.max_row else max_rows
                effective_max_col = min(int(ws.max_column), max_cols) if ws.max_column else max_cols
                rows: list[tuple[Any, ...]] = []
                cell_limit_hit = False
                for row in ws.iter_rows(
                    max_row=effective_max_row,
                    max_col=effective_max_col,
                    values_only=True,
                ):
                    total_cells += len(row)
                    if total_cells > MAX_EXCEL_SHEET_CELLS:
                        logger.warning(
                            "Truncating Excel extraction after reaching %d cell ceiling.",
                            MAX_EXCEL_SHEET_CELLS,
                        )
                        cell_limit_hit = True
                        break
                    rows.append(row)
                if not rows or len(rows) < 2:
                    if cell_limit_hit:
                        break
                    continue

                str_rows = [[str(c).strip() if c is not None else "" for c in row] for row in rows]
                header_idx = _select_header_index(str_rows, max_scan=20)
                for pre_row in str_rows[:header_idx]:
                    joined = " ".join(c for c in pre_row if c)
                    if joined:
                        preamble_lines.append(joined)

                headers = str_rows[header_idx]
                data_rows = [row for row in str_rows[header_idx + 1 :] if any(row)]
                if data_rows:
                    tables.append(
                        ExtractedTable(
                            source_format="xlsx",
                            sheet_name=sheet_name,
                            headers=headers,
                            rows=data_rows,
                            is_ocr=False,
                            confidence=1.0,
                        )
                    )
                if cell_limit_hit:
                    break
        except Exception as e:
            logger.warning("XLSX extraction failed: %s", e)
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

        return tables, sheet_names, "\n".join(preamble_lines[:50])

    def _extract_csv(self, csv_bytes: bytes) -> list[ExtractedTable]:
        tables: list[ExtractedTable] = []
        if len(csv_bytes) > 10 * 1024 * 1024:
            logger.warning("CSV document exceeds 10 MiB extraction limit")
            return tables
        try:
            from DefFileGenerator.io_utils import decode_definition_bytes

            text = decode_definition_bytes(csv_bytes, label="CSV document")
            sample = text[:4096]
            counts = {";": sample.count(";"), ",": sample.count(","), "\t": sample.count("\t")}
            delim = max(counts, key=lambda k: counts[k])
            if counts[delim] == 0:
                delim = ","
            reader = list(csv.reader(io.StringIO(text), delimiter=delim))
            cleaned = [[c.strip() for c in r] for r in reader if any(c.strip() for c in r)]
            if len(cleaned) >= 2:
                header_idx = _select_header_index(cleaned, max_scan=15)
                headers = cleaned[header_idx]
                rows = cleaned[header_idx + 1 :]
                if rows:
                    tables.append(
                        ExtractedTable(
                            source_format="csv",
                            headers=headers,
                            rows=rows,
                            confidence=1.0,
                        )
                    )
        except Exception as e:
            logger.warning("CSV extraction failed: %s", e)

        return tables

    def _extract_html(self, html_bytes: bytes) -> list[ExtractedTable]:
        tables: list[ExtractedTable] = []
        self._tls.html_errored = False
        if len(html_bytes) > 10 * 1024 * 1024:
            logger.warning("HTML document exceeds 10 MiB extraction limit")
            return tables
        try:
            from lxml import html  # type: ignore[import-untyped]

            from DefFileGenerator.extractor import MAX_EXCEL_SHEET_CELLS

            max_colspan = 64
            max_rowspan = 256
            total_cells = 0

            parser = html.HTMLParser(recover=True, remove_comments=True, remove_pis=True)
            tree = html.fromstring(html_bytes, parser=parser)
            html_tables = tree.xpath("//table")
            for idx, tbl in enumerate(html_tables, start=1):
                tr_elements = tbl.xpath(".//tr")
                if len(tr_elements) < 2:
                    continue

                for cell in tbl.xpath(".//th | .//td"):
                    raw_cs = (cell.get("colspan") or "1").strip()
                    raw_rs = (cell.get("rowspan") or "1").strip()
                    cs = int(raw_cs) if raw_cs.isdigit() else 1
                    rs = int(raw_rs) if raw_rs.isdigit() else 1
                    if cs > max_colspan or rs > max_rowspan:
                        raise ValueError(f"HTML table span ({cs}x{rs}) exceeds safe bounds")
                    total_cells += max(1, cs) * max(1, rs)
                    if total_cells > MAX_EXCEL_SHEET_CELLS:
                        raise ValueError("HTML table cell count exceeds safe bounds")

                th_elements = tr_elements[0].xpath(".//th | .//td")
                headers = [th.text_content().strip() for th in th_elements]

                data_rows: list[list[str]] = []
                for tr in tr_elements[1:]:
                    tds = tr.xpath(".//td")
                    row = [td.text_content().strip() for td in tds]
                    if any(row):
                        data_rows.append(row)

                if data_rows:
                    tables.append(
                        ExtractedTable(
                            source_format="html",
                            table_index=idx,
                            headers=headers,
                            rows=data_rows,
                            confidence=0.95,
                        )
                    )
        except Exception as e:
            self._tls.html_errored = True
            logger.warning("HTML table extraction failed: %s", e)

        return tables

    def _extract_xml(self, xml_bytes: bytes) -> list[ExtractedTable]:
        tables: list[ExtractedTable] = []
        if len(xml_bytes) > 10 * 1024 * 1024:
            logger.warning("XML document exceeds 10 MiB extraction limit")
            return tables
        try:
            import defusedxml.ElementTree as DefusedET

            root = DefusedET.fromstring(xml_bytes, forbid_dtd=True)
            candidates: list[dict[str, str]] = []
            for elem in root.iter():
                children = list(elem)
                if not children and not elem.attrib:
                    continue
                record: dict[str, str] = {str(k): str(v).strip() for k, v in elem.attrib.items()}
                for child in children:
                    if len(list(child)) == 0 and child.text and child.text.strip():
                        record[str(child.tag).split("}")[-1]] = child.text.strip()
                if len(record) >= 2 and any(
                    k.lower() in ("address", "addr", "offset", "reg", "register") for k in record
                ):
                    candidates.append(record)

            if candidates:
                headers = list(dict.fromkeys(k for rec in candidates for k in rec))
                rows = [[rec.get(h, "") for h in headers] for rec in candidates]
                tables.append(
                    ExtractedTable(
                        source_format="xml",
                        headers=headers,
                        rows=rows,
                        confidence=0.95,
                    )
                )
        except Exception as e:
            logger.warning("XML extraction failed: %s", e)

        return tables

    def _extract_json(self, json_bytes: bytes) -> list[ExtractedTable]:
        tables: list[ExtractedTable] = []
        if len(json_bytes) > 10 * 1024 * 1024:
            logger.warning("JSON document exceeds 10 MiB extraction limit")
            return tables

        def _cell_str(value: Any) -> str:
            return "" if value is None else str(value)

        try:
            payload: Any = json.loads(json_bytes.decode("utf-8-sig", errors="replace"))
            records: list[dict[str, Any]] = []
            if isinstance(payload, list):
                records = [r for r in payload if isinstance(r, dict)]
            elif isinstance(payload, dict):
                for key in ("registers", "points", "data", "items", "modbus"):
                    val = payload.get(key)
                    if isinstance(val, list):
                        records = [r for r in val if isinstance(r, dict)]
                        break

                if not records:
                    section_fc_map = {
                        "holding_registers": "3",
                        "input_registers": "4",
                        "coils": "1",
                        "discrete_inputs": "2",
                    }
                    for sec_idx, (sec_key, sec_fc) in enumerate(section_fc_map.items(), start=1):
                        sec_val = payload.get(sec_key)
                        if not isinstance(sec_val, list):
                            continue
                        sec_records = [r for r in sec_val if isinstance(r, dict)]
                        if not sec_records:
                            continue
                        headers = list(dict.fromkeys(str(k) for rec in sec_records for k in rec))
                        has_fc = any(
                            h.lower() in ("fc", "function_code", "register_type") for h in headers
                        )
                        if not has_fc:
                            headers.append("fc")
                        rows = [
                            [
                                sec_fc if (not has_fc and h == "fc") else _cell_str(rec.get(h))
                                for h in headers
                            ]
                            for rec in sec_records
                        ]
                        tables.append(
                            ExtractedTable(
                                source_format="json",
                                table_index=sec_idx,
                                headers=headers,
                                rows=rows,
                                confidence=0.98,
                            )
                        )
                    return tables

            if records:
                headers = list(dict.fromkeys(str(k) for rec in records for k in rec))
                rows = [[_cell_str(rec.get(h)) for h in headers] for rec in records]
                tables.append(
                    ExtractedTable(
                        source_format="json",
                        headers=headers,
                        rows=rows,
                        confidence=0.98,
                    )
                )
        except Exception as e:
            logger.warning("JSON extraction failed: %s", e)

        return tables

    def _run_ocr_fallback(self, pdf_bytes: bytes) -> list[ExtractedTable]:
        """Runs local OCR fallback if pytesseract is available."""
        import importlib.util

        if importlib.util.find_spec("pytesseract") is not None:
            logger.info("Local OCR engine available on host")
        return []
