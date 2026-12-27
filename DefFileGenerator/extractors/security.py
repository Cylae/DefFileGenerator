#!/usr/bin/env python3
"""Security limits, archive/PDF guards, and lazy optional dependency loaders."""

from __future__ import annotations

import importlib
import importlib.util
import io
import logging
import os
import re
import sys
import threading
import zipfile
from functools import lru_cache
from pathlib import PurePosixPath
from typing import Any

try:
    import xlrd as xlrd  # type: ignore[import-untyped]
except ImportError:
    xlrd = None

logger = logging.getLogger("DefFileGenerator.extractor")

MAX_EXCEL_SHEET_CELLS = 2_000_000
MAX_EXCEL_INPUT_BYTES = 128 * 1024 * 1024
MAX_EXCEL_ARCHIVE_BYTES = 128 * 1024 * 1024
MAX_EXCEL_ARCHIVE_MEMBER_BYTES = 64 * 1024 * 1024
MAX_EXCEL_ARCHIVE_MEMBERS = 4096
MAX_DOCUMENT_INPUT_BYTES = 128 * 1024 * 1024
MAX_PDF_PAGES = 10_000
MAX_HEADER_COLUMNS = 16_384

SUPPORTED_EXTRACT_EXTENSIONS: frozenset[str] = frozenset(
    {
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
)


class ExtractionError(RuntimeError):
    """Input parsing or resource limits prevented complete register extraction."""

    def __init__(self, message: str, *, code: str | None = None) -> None:
        super().__init__(message)
        self.code = code


def _check_zip_member_path(filename: str) -> str:
    """Reject ZipSlip path traversal, drive letters, NUL bytes, and absolute paths."""
    if "\x00" in filename:
        raise ExtractionError("Archive member contains NUL byte.")
    normalized = filename.replace("\\", "/")
    if normalized.startswith("/") or re.match(r"^[A-Za-z]:", normalized):
        raise ExtractionError(f"Archive member uses prohibited absolute path: {filename!r}")
    parts = PurePosixPath(normalized).parts
    if any(part == ".." for part in parts):
        raise ExtractionError(f"Archive member escapes archive root (ZipSlip): {filename!r}")
    return normalized


def _read_document_data(filepath: str) -> bytes:
    """Bound reads on the opened file, even if it grows during extraction."""
    ext_mod = sys.modules.get("DefFileGenerator.extractor")
    max_bytes = int(
        getattr(ext_mod, "MAX_DOCUMENT_INPUT_BYTES", MAX_DOCUMENT_INPUT_BYTES)
        if ext_mod is not None
        else MAX_DOCUMENT_INPUT_BYTES
    )
    data = io.BytesIO()
    with open(filepath, "rb") as source:
        while chunk := source.read(min(65536, max_bytes + 1 - data.tell())):
            if data.tell() + len(chunk) > max_bytes:
                raise ExtractionError(
                    f"Document exceeds the maximum input size of {max_bytes} bytes."
                )
            data.write(chunk)
    return data.getvalue()


def is_delimited_text(path: str | os.PathLike[str]) -> bool:
    """Recognize tabular TXT inputs without treating adjacent release notes as manuals."""
    with open(path, "rb") as stream:
        sample = stream.read(4096)
    first_line = sample.split(b"\n", 1)[0]
    return any(separator in first_line for separator in (b",", b";", b"\t"))


def _read_excel_data(filepath: str) -> bytes:
    with open(filepath, "rb") as source:
        size = os.fstat(source.fileno()).st_size
        if size > MAX_EXCEL_INPUT_BYTES:
            raise ExtractionError(
                f"Excel workbook exceeds the maximum input size of {MAX_EXCEL_INPUT_BYTES} bytes."
            )
        data = source.read(size + 1)
    if len(data) != size:
        raise ExtractionError("Excel workbook changed size while being read.")
    return data


class _BoundedZipStream:
    """File-like wrapper that bounds decompressed bytes read from a ZipExtFile."""

    def __init__(
        self,
        stream: Any,
        member_limit: int,
        total_remaining: int,
        archive_limit: int | None = None,
    ) -> None:
        self._stream = stream
        self._member_limit = member_limit
        self._total_remaining = total_remaining
        self._archive_limit = total_remaining if archive_limit is None else archive_limit
        self.bytes_read = 0

    def read(self, size: int = -1) -> bytes:
        max_allowed = min(
            self._member_limit - self.bytes_read,
            self._total_remaining - self.bytes_read,
        )
        if size is None or size < 0:
            chunk: bytes = self._stream.read(max_allowed + 1)
        else:
            chunk = self._stream.read(min(size, max_allowed + 1))
        self.bytes_read += len(chunk)
        if self.bytes_read > self._member_limit:
            raise ExtractionError(
                "Excel workbook exceeds the maximum expanded archive member size "
                f"of {self._member_limit} bytes."
            )
        if self.bytes_read > self._total_remaining:
            raise ExtractionError(
                "Excel workbook exceeds the maximum expanded archive size "
                f"of {self._archive_limit} bytes."
            )
        return chunk


def _check_excel_archive(
    data: bytes,
    *,
    max_archive_bytes: int | None = None,
    max_member_bytes: int | None = None,
    max_sheet_cells: int | None = None,
    has_defusedxml: bool | None = None,
    et_mod: Any = None,
) -> None:
    archive_limit = MAX_EXCEL_ARCHIVE_BYTES if max_archive_bytes is None else max_archive_bytes
    member_limit = MAX_EXCEL_ARCHIVE_MEMBER_BYTES if max_member_bytes is None else max_member_bytes
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        members = archive.infolist()
        if len(members) > MAX_EXCEL_ARCHIVE_MEMBERS:
            raise ExtractionError(
                f"Excel workbook exceeds the maximum archive member count of {MAX_EXCEL_ARCHIVE_MEMBERS}."
            )
        if any(member.file_size > member_limit for member in members):
            raise ExtractionError(
                "Excel workbook exceeds the maximum expanded archive member size "
                f"of {member_limit} bytes."
            )
        if sum(member.file_size for member in members) > archive_limit:
            raise ExtractionError(
                "Excel workbook exceeds the maximum expanded archive size "
                f"of {archive_limit} bytes."
            )
        # openpyxl expands merged ranges before exposing worksheet dimensions.
        # Validate those ranges on compressed input before allowing it to allocate cells,
        # and bound actual decompressed bytes across all members against spoofed headers.
        total_decompressed = 0
        for member in members:
            raw_norm_name = _check_zip_member_path(member.filename)
            with archive.open(member) as raw_member:
                bounded = _BoundedZipStream(
                    raw_member,
                    member_limit,
                    archive_limit - total_decompressed,
                    archive_limit=archive_limit,
                )
                norm_member_name = raw_norm_name.lstrip("./").lower()
                if norm_member_name.endswith(".xml") and (
                    norm_member_name.startswith("xl/") or "sheet" in norm_member_name
                ):
                    _check_merged_ranges(
                        bounded,
                        max_sheet_cells=max_sheet_cells,
                        has_defusedxml=has_defusedxml,
                        et_mod=et_mod,
                    )
                elif norm_member_name.endswith((".xml", ".rels")):
                    use_defusedxml = HAS_DEFUSEDXML if has_defusedxml is None else has_defusedxml
                    et_backend = ET if et_mod is None else et_mod
                    if not use_defusedxml or et_backend is None:
                        raise ExtractionError("defusedxml is required to inspect OOXML parts.")
                    try:
                        for _, element in et_backend.iterparse(bounded, forbid_dtd=True):
                            element.clear()
                    except SECURITY_EXCEPTIONS as exc:
                        raise ExtractionError(
                            f"Invalid OOXML XML: prohibited DTD/entity in '{member.filename}': {exc}"
                        ) from exc
                    except XML_PARSE_ERRORS as exc:
                        if norm_member_name.startswith("docprops/"):
                            while bounded.read(65536):
                                pass
                        else:
                            raise ExtractionError(
                                f"Invalid OOXML XML '{member.filename}': {exc}"
                            ) from exc
                else:
                    while bounded.read(65536):
                        pass
                total_decompressed += bounded.bytes_read


def _check_merged_ranges(
    sheet: Any,
    *,
    max_sheet_cells: int | None = None,
    has_defusedxml: bool | None = None,
    et_mod: Any = None,
) -> None:
    cell_limit = MAX_EXCEL_SHEET_CELLS if max_sheet_cells is None else max_sheet_cells
    use_defusedxml = HAS_DEFUSEDXML if has_defusedxml is None else has_defusedxml
    et_backend = ET if et_mod is None else et_mod
    if not use_defusedxml or et_backend is None:
        raise ExtractionError("defusedxml is required to inspect Excel worksheet XML.")
    if not HAS_OPENPYXL or openpyxl is None:
        raise ExtractionError("openpyxl is required to inspect Excel worksheet XML.")
    total = 0
    try:
        from openpyxl.utils import range_boundaries

        for _, element in et_backend.iterparse(sheet, forbid_dtd=True):
            if element.tag.rsplit("}", 1)[-1] == "mergeCell":
                x1, y1, x2, y2 = range_boundaries(element.attrib["ref"])
                if None in (x1, x2, y1, y2) or x1 > x2 or y1 > y2:
                    raise ExtractionError("Invalid merged Excel cell bounds.")
                total += (x2 - x1 + 1) * (y2 - y1 + 1)
                if total > cell_limit:
                    raise ExtractionError(f"Excel merged regions exceed {cell_limit} cells.")
            element.clear()
    except SECURITY_EXCEPTIONS + XML_PARSE_ERRORS + (KeyError, ValueError, TypeError) as exc:
        raise ExtractionError(f"Invalid worksheet XML or merged cell range: {exc}") from exc


# -----------------------------------------------------------------------------
# Optional Dependencies and Safe Parser Fallbacks
# -----------------------------------------------------------------------------


class _LazyModule:
    """Defer a heavy optional import (~0.2 s each) until its first attribute access.

    Keeps CLI start-up fast for commands that never read Excel or PDF documents,
    while preserving the module-level names that callers and tests rely on.
    """

    def __init__(self, name: str) -> None:
        self._name = name
        self._module: Any = None
        self._lock = threading.Lock()

    def __getattr__(self, attr: str) -> Any:
        if self._module is None:
            with self._lock:
                if self._module is None:
                    self._module = importlib.import_module(self._name)
        return getattr(self._module, attr)


HAS_OPENPYXL = importlib.util.find_spec("openpyxl") is not None
openpyxl: Any = _LazyModule("openpyxl") if HAS_OPENPYXL else None

HAS_PDFPLUMBER = importlib.util.find_spec("pdfplumber") is not None
pdfplumber: Any = _LazyModule("pdfplumber") if HAS_PDFPLUMBER else None


@lru_cache(maxsize=1)
def _pdf_errors() -> tuple[type[BaseException], ...]:
    """Exception types raised by the PDF backend for malformed documents."""
    try:
        from pdfminer.pdfparser import PDFSyntaxError
        from pdfplumber.utils.exceptions import PdfminerException
    except ImportError:
        return (Exception,)
    return (PDFSyntaxError, PdfminerException)


ET: Any = None
SECURITY_EXCEPTIONS: tuple[type[BaseException], ...]
try:
    from defusedxml import ElementTree as _ET
    from defusedxml.common import (
        DefusedXmlException,
        DTDForbidden,
        EntitiesForbidden,
        ExternalReferenceForbidden,
    )

    ET = _ET
    HAS_DEFUSEDXML = True
    SECURITY_EXCEPTIONS = (
        DefusedXmlException,
        DTDForbidden,
        EntitiesForbidden,
        ExternalReferenceForbidden,
    )
except ImportError:
    ET = None
    HAS_DEFUSEDXML = False
    SECURITY_EXCEPTIONS = (Exception,)

XML_PARSE_ERRORS: tuple[type[BaseException], ...]
try:
    from defusedxml.ElementTree import ParseError as DefusedParseError

    XML_PARSE_ERRORS = (DefusedParseError,)
except ImportError:
    XML_PARSE_ERRORS = (Exception,)
