#!/usr/bin/env python3
"""
Format-Agnostic Modbus Register Extractor Module (V2 Backward-Compatibility Facade).

Delegates extraction, column inference, and mapping to ``DefFileGenerator.extractors.*``
while preserving every historical import symbol and monkeypatch hook.
"""

from __future__ import annotations

import argparse
import csv
import json
import logging
import os
import sys
from collections.abc import Iterable, Iterator, Sequence
from contextlib import nullcontext
from pathlib import Path
from typing import Any, ClassVar

if not __package__:
    _pkg_parent = str(Path(__file__).resolve().parent.parent)
    if _pkg_parent not in sys.path:
        sys.path.insert(0, _pkg_parent)

from DefFileGenerator.def_gen import Generator as Generator
from DefFileGenerator.def_gen import peek_generator as peek_generator
from DefFileGenerator.extractors import columns as _columns
from DefFileGenerator.extractors import docx as _docx
from DefFileGenerator.extractors import excel as _excel
from DefFileGenerator.extractors import html as _html
from DefFileGenerator.extractors import mapper as _mapper
from DefFileGenerator.extractors import markdown as _markdown
from DefFileGenerator.extractors import pdf as _pdf
from DefFileGenerator.extractors import security as _security
from DefFileGenerator.extractors import structured as _structured
from DefFileGenerator.extractors import yaml_sunspec as _yaml_sunspec
from DefFileGenerator.extractors.columns import (
    COLUMN_MAPPING as _DEFAULT_COLUMN_MAPPING,
)
from DefFileGenerator.extractors.columns import (
    MODBUS_HEADER_KEYWORDS as MODBUS_HEADER_KEYWORDS,
)
from DefFileGenerator.extractors.columns import (
    NAME_INDICATOR_TERMS as NAME_INDICATOR_TERMS,
)
from DefFileGenerator.extractors.columns import (
    NON_ADDRESS_COLUMN_TERMS as NON_ADDRESS_COLUMN_TERMS,
)
from DefFileGenerator.extractors.columns import (
    PDF_COMM_KEYWORDS as PDF_COMM_KEYWORDS,
)
from DefFileGenerator.extractors.columns import (
    PDF_METADATA_KEYWORDS as PDF_METADATA_KEYWORDS,
)
from DefFileGenerator.extractors.columns import (
    RE_ADDR_RANGE as RE_ADDR_RANGE,
)
from DefFileGenerator.extractors.columns import (
    RE_CLEAN_WHITESPACE as RE_CLEAN_WHITESPACE,
)
from DefFileGenerator.extractors.columns import (
    RE_COMPACT_DIGITS as RE_COMPACT_DIGITS,
)
from DefFileGenerator.extractors.columns import (
    RE_FIRST_ADDR_CANDIDATE as RE_FIRST_ADDR_CANDIDATE,
)
from DefFileGenerator.extractors.columns import (
    RE_HEADER_ALNUM as RE_HEADER_ALNUM,
)
from DefFileGenerator.extractors.columns import (
    RE_HEURISTIC_RW as RE_HEURISTIC_RW,
)
from DefFileGenerator.extractors.columns import (
    RE_HEURISTIC_TYPE as RE_HEURISTIC_TYPE,
)
from DefFileGenerator.extractors.columns import (
    RE_HEURISTIC_UNIT as RE_HEURISTIC_UNIT,
)
from DefFileGenerator.extractors.columns import (
    RE_HEX_OR_DEC as RE_HEX_OR_DEC,
)
from DefFileGenerator.extractors.columns import (
    _cached_header_score as _cached_header_score,
)
from DefFileGenerator.extractors.columns import (
    _section_register_type as _section_register_type,
)
from DefFileGenerator.extractors.ocr import (
    OCRBackend as OCRBackend,
)
from DefFileGenerator.extractors.ocr import (
    OCRTableResult as OCRTableResult,
)
from DefFileGenerator.extractors.ocr import (
    PytesseractOCRBackend as PytesseractOCRBackend,
)
from DefFileGenerator.extractors.ocr import (
    RapidOCRBackend as RapidOCRBackend,
)
from DefFileGenerator.extractors.ocr import (
    get_ocr_backend as get_ocr_backend,
)
from DefFileGenerator.extractors.ocr import (
    list_ocr_backends as list_ocr_backends,
)
from DefFileGenerator.extractors.ocr import (
    register_ocr_backend as register_ocr_backend,
)
from DefFileGenerator.extractors.ocr import (
    unregister_ocr_backend as unregister_ocr_backend,
)
from DefFileGenerator.extractors.security import (
    ET as ET,
)
from DefFileGenerator.extractors.security import (
    HAS_DEFUSEDXML as HAS_DEFUSEDXML,
)
from DefFileGenerator.extractors.security import (
    HAS_OPENPYXL as HAS_OPENPYXL,
)
from DefFileGenerator.extractors.security import (
    HAS_PDFPLUMBER as HAS_PDFPLUMBER,
)
from DefFileGenerator.extractors.security import (
    MAX_DOCUMENT_INPUT_BYTES as MAX_DOCUMENT_INPUT_BYTES,
)
from DefFileGenerator.extractors.security import (
    MAX_EXCEL_ARCHIVE_BYTES as MAX_EXCEL_ARCHIVE_BYTES,
)
from DefFileGenerator.extractors.security import (
    MAX_EXCEL_ARCHIVE_MEMBER_BYTES as MAX_EXCEL_ARCHIVE_MEMBER_BYTES,
)
from DefFileGenerator.extractors.security import (
    MAX_EXCEL_ARCHIVE_MEMBERS as MAX_EXCEL_ARCHIVE_MEMBERS,
)
from DefFileGenerator.extractors.security import (
    MAX_EXCEL_INPUT_BYTES as MAX_EXCEL_INPUT_BYTES,
)
from DefFileGenerator.extractors.security import (
    MAX_EXCEL_SHEET_CELLS as MAX_EXCEL_SHEET_CELLS,
)
from DefFileGenerator.extractors.security import (
    MAX_HEADER_COLUMNS as MAX_HEADER_COLUMNS,
)
from DefFileGenerator.extractors.security import (
    MAX_PDF_PAGES as MAX_PDF_PAGES,
)
from DefFileGenerator.extractors.security import (
    SECURITY_EXCEPTIONS as SECURITY_EXCEPTIONS,
)
from DefFileGenerator.extractors.security import (
    SUPPORTED_EXTRACT_EXTENSIONS as SUPPORTED_EXTRACT_EXTENSIONS,
)
from DefFileGenerator.extractors.security import (
    XML_PARSE_ERRORS as XML_PARSE_ERRORS,
)
from DefFileGenerator.extractors.security import (
    ExtractionError as ExtractionError,
)
from DefFileGenerator.extractors.security import (
    _BoundedZipStream as _BoundedZipStream,
)
from DefFileGenerator.extractors.security import (
    _LazyModule as _LazyModule,
)
from DefFileGenerator.extractors.security import (
    _pdf_errors as _pdf_errors,
)
from DefFileGenerator.extractors.security import (
    _read_document_data as _read_document_data,
)
from DefFileGenerator.extractors.security import (
    _read_excel_data as _read_excel_data,
)
from DefFileGenerator.extractors.security import (
    is_delimited_text as is_delimited_text,
)
from DefFileGenerator.extractors.security import (
    logger as logger,
)
from DefFileGenerator.extractors.security import (
    openpyxl as openpyxl,
)
from DefFileGenerator.extractors.security import (
    pdfplumber as pdfplumber,
)
from DefFileGenerator.extractors.security import (
    xlrd as xlrd,
)
from DefFileGenerator.extractors.structured import (
    _json_float as _json_float,
)
from DefFileGenerator.extractors.structured import (
    _json_register as _json_register,
)
from DefFileGenerator.extractors.structured import (
    _unique_json_fields as _unique_json_fields,
)
from DefFileGenerator.io_utils import (
    paths_refer_to_same_file as paths_refer_to_same_file,
)
from DefFileGenerator.io_utils import (
    staged_text_output as staged_text_output,
)


def _check_excel_archive(data: bytes) -> None:
    """Validate an Excel OOXML ZIP archive using current module limits."""
    _security._check_excel_archive(
        data,
        max_archive_bytes=MAX_EXCEL_ARCHIVE_BYTES,
        max_member_bytes=MAX_EXCEL_ARCHIVE_MEMBER_BYTES,
        max_sheet_cells=MAX_EXCEL_SHEET_CELLS,
        has_defusedxml=HAS_DEFUSEDXML,
        et_mod=ET,
    )


def _check_merged_ranges(sheet: Any) -> None:
    """Validate Excel merged cell ranges using current module globals."""
    _security._check_merged_ranges(
        sheet,
        has_defusedxml=HAS_DEFUSEDXML,
        et_mod=ET,
        max_sheet_cells=MAX_EXCEL_SHEET_CELLS,
    )


class Extractor:
    """
    Extracts, maps, and normalizes Modbus registers from various manufacturer formats.

    Attributes:
        mapping: Optional user-supplied dictionary mapping target fields to source column names.
        COLUMN_MAPPING: Comprehensive dictionary of standard synonyms for Modbus table headers.
    """

    COLUMN_MAPPING: ClassVar[dict[str, list[str]]] = _DEFAULT_COLUMN_MAPPING

    def __init__(self, mapping: dict[str, str] | None = None) -> None:
        self.mapping = mapping or {}
        self.diagnostics: list[dict[str, Any]] | None = None

    def _report(self, line: int, code: str, field: str, message: str) -> None:
        if self.diagnostics is not None:
            self.diagnostics.append(
                {"line": line, "code": code, "field": field, "message": message}
            )

    @staticmethod
    def normalize_type(t: Any) -> str:
        """Normalize a raw Modbus type token using Generator normalization."""
        return _columns.normalize_type(t)

    @staticmethod
    def _fuzzy_header_score(source: str, patterns: Iterable[str]) -> float:
        return _columns.fuzzy_header_score(source, patterns)

    @staticmethod
    def _fuzzy_header_matches(source: str, patterns: Iterable[str]) -> bool:
        return Extractor._fuzzy_header_score(source, patterns) >= 0.75

    @staticmethod
    def _infer_table_columns(table: list[list[Any]]) -> list[str] | None:
        return _columns.infer_table_columns(table)

    @staticmethod
    def _is_secondary_header_row(row: Sequence[Any]) -> bool:
        return _columns.is_secondary_header_row(row)

    @staticmethod
    def _evaluate_formula_cell(val: Any, evaluated_rows: list[list[Any]]) -> Any:
        return _excel.evaluate_formula_cell(val, evaluated_rows)

    @staticmethod
    def _process_sheet_rows(
        rows: Sequence[Sequence[Any]], *, sheet_name: str = ""
    ) -> Iterator[dict[str, Any]]:
        return _excel.process_sheet_rows(rows, sheet_name=sheet_name)

    @staticmethod
    def _iter_excel_sheets(
        filepath: str, sheet_name: str | None = None
    ) -> Iterator[tuple[str, Iterator[dict[str, Any]]]]:
        return _excel.iter_excel_sheets(
            filepath,
            sheet_name,
            has_openpyxl=HAS_OPENPYXL,
            openpyxl_mod=openpyxl,
            xlrd_mod=xlrd,
            max_sheet_cells=MAX_EXCEL_SHEET_CELLS,
            max_archive_bytes=MAX_EXCEL_ARCHIVE_BYTES,
            max_member_bytes=MAX_EXCEL_ARCHIVE_MEMBER_BYTES,
            has_defusedxml=HAS_DEFUSEDXML,
            et_mod=ET,
            check_archive_fn=_check_excel_archive,
        )

    def extract_from_excel(
        self, filepath: str, sheet_name: str | None = None
    ) -> Iterator[Iterator[dict[str, Any]]]:
        """Extract register tables from an Excel (.xlsx/.xlsm/.xls) workbook."""
        if not filepath.lower().endswith(".xls") and not HAS_OPENPYXL:
            logging.error("openpyxl is required for Excel extraction.")
            return iter([])
        if filepath.lower().endswith(".xls") and xlrd is None:
            logging.error("xlrd is required for legacy Excel extraction.")
            return iter([])
        return (rows for _, rows in self._iter_excel_sheets(filepath, sheet_name=sheet_name))

    def extract_from_pdf(
        self,
        filepath: str,
        pages: int | list[int | str] | str | None = None,
        *,
        enable_ocr: bool = False,
        ocr_backend: OCRBackend | None = None,
    ) -> Iterator[Iterator[dict[str, Any]]]:
        """Extract bounded register tables from a PDF document."""
        return _pdf.extract_from_pdf(
            filepath,
            pages,
            has_pdfplumber=HAS_PDFPLUMBER,
            pdfplumber_mod=pdfplumber,
            enable_ocr=enable_ocr,
            ocr_backend=ocr_backend,
            report_fn=self._report,
        )

    def extract_from_csv(self, filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
        """Extract register rows from delimited CSV, TSV, or TXT files."""
        return _structured.extract_from_csv(
            filepath,
            csv_mod=csv,
            report_fn=self._report,
        )

    def extract_from_xml(self, filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
        """Extract register rows from an XML file using defusedxml."""
        return _structured.extract_from_xml(
            filepath,
            has_defusedxml=HAS_DEFUSEDXML,
            et_mod=ET,
        )

    def extract_from_json(self, filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
        """Extract register rows from a structured Modbus or SunSpec JSON file."""
        return _structured.extract_from_json(filepath)

    def extract_from_markdown(self, filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
        """Extract register tables from a Markdown (.md) document."""
        return _markdown.extract_from_markdown(filepath)

    def extract_from_html(self, filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
        """Extract register tables from an HTML (.html / .htm) document."""
        return _html.extract_from_html(filepath)

    def extract_from_docx(self, filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
        """Extract register tables from a Word (.docx) OOXML document."""
        return _docx.extract_from_docx(
            filepath,
            has_defusedxml=HAS_DEFUSEDXML,
            et_mod=ET,
        )

    def extract_from_yaml(self, filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
        """Extract register tables from a YAML (.yaml / .yml) document."""
        return _yaml_sunspec.extract_from_yaml(filepath)

    def extract_from_sunspec_json(self, filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
        """Extract register rows from an official SunSpec model_<id>.json file."""
        return _yaml_sunspec.extract_from_sunspec_json(filepath)

    def extract_file(
        self,
        filepath: str | os.PathLike[str],
        *,
        sheet_name: str | None = None,
        pages: int | list[int | str] | str | None = None,
        enable_ocr: bool = False,
        ocr_backend: OCRBackend | None = None,
    ) -> Iterator[Iterator[dict[str, Any]]]:
        """Canonical dispatch facade extracting register tables across all supported formats."""
        path_str = os.fspath(filepath)
        ext = os.path.splitext(path_str)[1].lower()
        if ext in {".xlsx", ".xls", ".xlsm", ".xltx", ".xltm"}:
            return self.extract_from_excel(path_str, sheet_name=sheet_name)
        if ext == ".pdf":
            if enable_ocr or ocr_backend is not None:
                return self.extract_from_pdf(
                    path_str, pages, enable_ocr=enable_ocr, ocr_backend=ocr_backend
                )
            return self.extract_from_pdf(path_str, pages)
        if ext in {".csv", ".tsv", ".txt"}:
            return self.extract_from_csv(path_str)
        if ext == ".xml":
            return self.extract_from_xml(path_str)
        if ext == ".json":
            return self.extract_from_json(path_str)
        if ext == ".md":
            return self.extract_from_markdown(path_str)
        if ext in {".html", ".htm"}:
            return self.extract_from_html(path_str)
        if ext == ".docx":
            return self.extract_from_docx(path_str)
        if ext in {".yaml", ".yml"}:
            return self.extract_from_yaml(path_str)
        raise ExtractionError(
            f"Unsupported extraction extension: {ext!r}",
            code="UNSUPPORTED_EXTENSION",
        )

    def _normalize_scaling(self, row: dict[str, Any], line: int) -> None:
        _columns.normalize_scaling(row, line, report_fn=self._report)

    def map_and_clean(
        self,
        tables: Iterable[Iterable[dict[str, Any]]] | None,
        address_offset: int = 0,
        *,
        canonical_tags: bool = False,
        expand_bitfields: bool = False,
        address_convention: str = "none",
    ) -> Iterator[dict[str, Any]]:
        """Map extracted tables to canonical Webdyn fields and normalize register rows."""
        return _mapper.map_and_clean(
            tables,
            address_offset,
            mapping=self.mapping,
            diagnostics=self.diagnostics,
            report_fn=self._report,
            fuzzy_score_fn=self._fuzzy_header_score,
            normalize_scaling_fn=self._normalize_scaling,
            canonical_tags=canonical_tags,
            expand_bitfields=expand_bitfields,
            address_convention=address_convention,
        )


def main() -> None:
    """Command-line entrypoint for the standalone extractor script."""
    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
    parser = argparse.ArgumentParser(description="Extract register information from documentation.")
    parser.add_argument(
        "input_file",
        help="Path to input document (PDF, Excel, CSV, TSV, delimited TXT, XML, JSON, MD, HTML, DOCX, YAML)",
    )
    parser.add_argument("-o", "--output", help="Output simplified CSV destination")
    parser.add_argument("--mapping", help="Path to JSON column mapping file")
    parser.add_argument("--sheet", help="Target Excel sheet name")
    parser.add_argument("--pages", help="Target PDF page numbers (e.g. 1,2,5-8)")
    parser.add_argument(
        "--enable-ocr",
        action="store_true",
        help="Enable optional OCR fallback for scanned raster PDFs",
    )
    parser.add_argument(
        "--address-offset",
        type=int,
        default=0,
        help="Global address offset shift",
    )
    args = parser.parse_args()

    if args.output and paths_refer_to_same_file(args.input_file, args.output):
        logging.error("The output file must differ from the source file.")
        sys.exit(1)

    mapping: dict[str, Any] = {}
    if args.mapping:
        with open(args.mapping, encoding="utf-8") as f:
            loaded_mapping = json.load(f)
        if not isinstance(loaded_mapping, dict):
            logging.error("Mapping file must contain a JSON object.")
            sys.exit(1)
        mapping = loaded_mapping
    extractor = Extractor(mapping)
    ext = os.path.splitext(args.input_file)[1].lower()
    if ext not in SUPPORTED_EXTRACT_EXTENSIONS:
        logging.error(f"Unsupported extension: {ext}")
        sys.exit(1)
    raw = extractor.extract_file(
        args.input_file,
        sheet_name=args.sheet,
        pages=args.pages,
        enable_ocr=args.enable_ocr,
    )

    mapped = list(extractor.map_and_clean(raw, args.address_offset))

    fieldnames = [
        "Name",
        "Tag",
        "RegisterType",
        "Address",
        "Type",
        "Factor",
        "Offset",
        "Unit",
        "Action",
        "ScaleFactor",
    ]
    sanitized_rows = [
        {key: Generator.sanitize_csv_field(row.get(key, "")) for key in fieldnames}
        for row in mapped
    ]

    output_context = staged_text_output(args.output) if args.output else nullcontext(sys.stdout)
    with output_context as out:
        writer = csv.DictWriter(
            out,
            fieldnames=fieldnames,
            extrasaction="ignore",
        )
        writer.writeheader()
        writer.writerows(sanitized_rows)


if __name__ == "__main__":
    main()
