#!/usr/bin/env python3
"""Optional pluggable OCR adapter for scanned raster PDF register extraction."""

from __future__ import annotations

import importlib
import importlib.util
import io
import logging
import math
import re
import threading
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from typing import Any, Protocol, runtime_checkable

from .security import MAX_PDF_PAGES, ExtractionError

logger = logging.getLogger("DefFileGenerator.extractor.ocr")

_OCR_ADDR_LINE_RE = re.compile(
    r"^\s*(0x[0-9a-fA-F]{1,8}|[0-9a-fA-F]{1,4}h|\d{1,6})\s{2,}(.+)$",
    re.IGNORECASE,
)
_OCR_SPLIT_RE = re.compile(r"\t+|\s{2,}")
_OCR_TYPE_RE = re.compile(
    r"^(?:[UISF](?:8|16|32|64)(?:_(?:W|B|WB))?|U?INT(?:8|16|32|64)|SINT(?:16|32)|"
    r"FLOAT(?:32|64)?|DOUBLE|BOOL(?:EAN)?|BIT(?:S|MAP|FIELD)?\d*|STR(?:ING)?\d*|ASCII)$",
    re.IGNORECASE,
)
_OCR_RW_RE = re.compile(r"^(?:RO|RW|WO|R/W|R|W|READ(?:/WRITE)?|WRITE)$", re.IGNORECASE)
_OCR_NUM_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$")


@dataclass(frozen=True)
class OCRTableResult:
    """Structured table returned by an OCRBackend implementation."""

    page_number: int
    headers: list[str]
    rows: list[list[str]]
    confidence: float = 0.75


@runtime_checkable
class OCRBackend(Protocol):
    """Protocol for pluggable OCR engines extracting register tables from scanned PDFs."""

    name: str

    def is_available(self) -> bool:
        """Return True when the backend's runtime dependencies are available."""

    def extract_ocr_tables(
        self, pdf_bytes: bytes, pages: Sequence[int] | None = None
    ) -> Sequence[Any]:
        """Extract candidate register tables from raw PDF bytes."""


def tag_ocr_row(row: dict[str, Any]) -> dict[str, Any]:
    """Mark an OCR-derived register row as requiring human review."""
    tagged = dict(row)
    tagged["is_ocr"] = True
    tagged["needs_review"] = True
    tagged["disposition"] = "REVIEW_REQUIRED"
    return tagged


def parse_ocr_text_lines(
    text: str, *, page_number: int = 1, confidence: float = 0.75
) -> list[OCRTableResult]:
    """Parse OCR-recognized page text lines into tabular register candidates."""
    rows: list[list[str]] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        parts = [p.strip() for p in _OCR_SPLIT_RE.split(line) if p.strip()]
        if len(parts) < 3:
            m = _OCR_ADDR_LINE_RE.match(line)
            if m:
                tail_parts = [p.strip() for p in m.group(2).split() if p.strip()]
                parts = [m.group(1).strip(), *tail_parts]
        if len(parts) < 3:
            continue

        addr = parts[0]
        if not re.fullmatch(r"(?:0x[0-9a-fA-F]{1,8}|[0-9a-fA-F]{1,4}h|\d{1,6})", addr, re.I):
            continue

        type_idx = next(
            (i for i, tok in enumerate(parts[1:], start=1) if _OCR_TYPE_RE.match(tok)),
            None,
        )
        if type_idx is None:
            continue

        dtype = parts[type_idx]
        remaining = [tok for i, tok in enumerate(parts[1:], start=1) if i != type_idx]
        rw = ""
        factor = ""
        unit = ""
        name_parts: list[str] = []
        for tok in remaining:
            if not rw and _OCR_RW_RE.match(tok):
                rw = tok
            elif not factor and _OCR_NUM_RE.match(tok) and name_parts:
                factor = tok
            elif not unit and len(tok) <= 6 and not tok.isdigit() and name_parts:
                unit = tok
            else:
                name_parts.append(tok)

        name = " ".join(name_parts).strip()
        if not name:
            continue
        rows.append([addr, name, dtype, factor or "1", unit, rw])

    if not rows:
        return []
    return [
        OCRTableResult(
            page_number=page_number,
            headers=["Address", "Name", "Type", "Factor", "Unit", "ReadWrite"],
            rows=rows,
            confidence=confidence,
        )
    ]


def ocr_tables_to_row_dicts(tables: Sequence[Any]) -> list[list[dict[str, Any]]]:
    """Convert OCR backend table results into row dicts marked with OCR review flags."""
    converted: list[list[dict[str, Any]]] = []
    for tbl in tables:
        if isinstance(tbl, dict):
            headers = [str(h).strip() for h in (tbl.get("headers") or [])]
            raw_rows = tbl.get("rows") or []
            raw_page = tbl.get("page_number")
            raw_conf = tbl.get("confidence")
        else:
            headers = [str(h).strip() for h in (getattr(tbl, "headers", None) or [])]
            raw_rows = getattr(tbl, "rows", None) or []
            raw_page = getattr(tbl, "page_number", None)
            raw_conf = getattr(tbl, "confidence", None)

        if raw_page is None:
            page_num = 1
        elif isinstance(raw_page, bool):
            raise ExtractionError("Boolean is not valid for OCR page_number.")
        else:
            page_num = int(raw_page)

        if raw_conf is None:
            conf = 0.75
        elif isinstance(raw_conf, bool):
            raise ExtractionError("Boolean is not valid for OCR confidence.")
        else:
            conf = float(raw_conf)
            if not math.isfinite(conf) or conf < 0.0:
                raise ExtractionError(f"Invalid OCR confidence value: {raw_conf!r}.")

        if not headers or not raw_rows:
            continue

        row_dicts: list[dict[str, Any]] = []
        for raw_row in raw_rows:
            if isinstance(raw_row, dict):
                row_dict = dict(raw_row)
            else:
                row_dict = {
                    headers[idx]: (str(cell).strip() if cell is not None else "")
                    for idx, cell in enumerate(raw_row)
                    if idx < len(headers) and headers[idx]
                }
            if any(str(v).strip() for v in row_dict.values() if v is not None):
                tagged = tag_ocr_row(row_dict)
                tagged.setdefault("ocr_confidence", conf)
                tagged.setdefault("page_number", page_num)
                row_dicts.append(tagged)
        if row_dicts:
            converted.append(row_dicts)
    return converted


class RapidOCRBackend:
    """Lazy adapter around optional ``rapidocr_onnxruntime``."""

    name: str = "rapidocr"

    def is_available(self) -> bool:
        return (
            importlib.util.find_spec("rapidocr_onnxruntime") is not None
            and importlib.util.find_spec("pdfplumber") is not None
        )

    def extract_ocr_tables(
        self, pdf_bytes: bytes, pages: Sequence[int] | None = None
    ) -> list[OCRTableResult]:
        if not self.is_available():
            raise ExtractionError(
                "E_PDF_SCANNED_OCR_REQUIRED: rapidocr_onnxruntime is not installed.",
                code="E_PDF_SCANNED_OCR_REQUIRED",
            )
        rapidocr_mod = importlib.import_module("rapidocr_onnxruntime")
        pdfplumber_mod = importlib.import_module("pdfplumber")
        numpy_mod = importlib.import_module("numpy")
        engine = rapidocr_mod.RapidOCR()

        results: list[OCRTableResult] = []
        with pdfplumber_mod.open(io.BytesIO(pdf_bytes)) as pdf:
            page_indices = (
                [p - 1 for p in pages if 1 <= p <= len(pdf.pages)]
                if pages
                else list(range(min(len(pdf.pages), MAX_PDF_PAGES)))
            )
            for idx in page_indices[:MAX_PDF_PAGES]:
                page = pdf.pages[idx]
                pil_img = page.to_image(resolution=200).original
                arr = numpy_mod.asarray(pil_img)
                ocr_out, _ = engine(arr)
                if not ocr_out:
                    continue
                lines = [str(item[1]) for item in ocr_out if len(item) >= 2 and item[1]]
                results.extend(
                    parse_ocr_text_lines("\n".join(lines), page_number=idx + 1, confidence=0.78)
                )
        return results


class PytesseractOCRBackend:
    """Lazy adapter around optional ``pytesseract``."""

    name: str = "pytesseract"

    def is_available(self) -> bool:
        return (
            importlib.util.find_spec("pytesseract") is not None
            and importlib.util.find_spec("PIL") is not None
            and importlib.util.find_spec("pdfplumber") is not None
        )

    def extract_ocr_tables(
        self, pdf_bytes: bytes, pages: Sequence[int] | None = None
    ) -> list[OCRTableResult]:
        if not self.is_available():
            raise ExtractionError(
                "E_PDF_SCANNED_OCR_REQUIRED: pytesseract is not installed.",
                code="E_PDF_SCANNED_OCR_REQUIRED",
            )
        pytesseract_mod = importlib.import_module("pytesseract")
        pdfplumber_mod = importlib.import_module("pdfplumber")

        results: list[OCRTableResult] = []
        with pdfplumber_mod.open(io.BytesIO(pdf_bytes)) as pdf:
            page_indices = (
                [p - 1 for p in pages if 1 <= p <= len(pdf.pages)]
                if pages
                else list(range(min(len(pdf.pages), MAX_PDF_PAGES)))
            )
            for idx in page_indices[:MAX_PDF_PAGES]:
                page = pdf.pages[idx]
                pil_img = page.to_image(resolution=200).original
                try:
                    text = str(pytesseract_mod.image_to_string(pil_img, timeout=30) or "")
                except RuntimeError as exc:
                    raise ExtractionError(f"OCR timed out on PDF page {idx + 1}: {exc}") from exc
                results.extend(parse_ocr_text_lines(text, page_number=idx + 1, confidence=0.72))
        return results


_REGISTRY_LOCK = threading.RLock()
_OCR_REGISTRY: dict[str, OCRBackend | type[Any] | Callable[[], OCRBackend]] = {}
_OCR_ORDER: list[str] = []


def register_ocr_backend(
    name: str,
    backend: OCRBackend | type[Any] | Callable[[], OCRBackend],
    *,
    prepend: bool = True,
) -> None:
    """Register a named OCR backend instance or factory in the global registry."""
    key = name.strip().lower()
    if not key:
        raise ValueError("OCR backend name must be non-empty.")
    with _REGISTRY_LOCK:
        _OCR_REGISTRY[key] = backend
        if key in _OCR_ORDER:
            _OCR_ORDER.remove(key)
        if prepend:
            _OCR_ORDER.insert(0, key)
        else:
            _OCR_ORDER.append(key)


def unregister_ocr_backend(name: str) -> None:
    """Remove a named OCR backend from the registry if present."""
    key = name.strip().lower()
    with _REGISTRY_LOCK:
        _OCR_REGISTRY.pop(key, None)
        if key in _OCR_ORDER:
            _OCR_ORDER.remove(key)


def list_ocr_backends() -> list[str]:
    """Return registered OCR backend names in priority order."""
    with _REGISTRY_LOCK:
        return list(_OCR_ORDER)


def get_ocr_backend(name: str | None = None) -> OCRBackend | None:
    """Resolve an available registered OCR backend, or None when none are available."""
    with _REGISTRY_LOCK:
        candidates = [name.strip().lower()] if name else list(_OCR_ORDER)
        entries = [(k, _OCR_REGISTRY.get(k)) for k in candidates]

    for _key, entry in entries:
        if entry is None:
            continue
        try:
            if isinstance(entry, type):
                backend = entry()
            elif callable(entry) and not isinstance(entry, OCRBackend):
                backend = entry()
            else:
                backend = entry
            if isinstance(backend, OCRBackend) and backend.is_available():
                return backend
        except Exception as exc:
            logger.debug("OCR backend availability check failed: %s", exc)
    return None


register_ocr_backend("rapidocr", RapidOCRBackend, prepend=False)
register_ocr_backend("pytesseract", PytesseractOCRBackend, prepend=False)
