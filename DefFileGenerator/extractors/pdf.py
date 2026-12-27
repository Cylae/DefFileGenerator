#!/usr/bin/env python3
"""PDF bounded table and borderless-text register extraction."""

from __future__ import annotations

import io
import logging
import os
import re
import sys
from collections.abc import Callable, Iterator, Sequence
from typing import Any

from .columns import (
    COLUMN_MAPPING,
    MODBUS_HEADER_KEYWORDS,
    NAME_INDICATOR_TERMS,
    NON_ADDRESS_COLUMN_TERMS,
    PDF_COMM_KEYWORDS,
    PDF_METADATA_KEYWORDS,
    RE_ADDR_RANGE,
    RE_CLEAN_WHITESPACE,
    RE_FIRST_ADDR_CANDIDATE,
    RE_HEX_OR_DEC,
    _section_register_type,
    apply_footnotes_to_row,
    extract_footnote_definitions,
    infer_table_columns,
    is_secondary_header_row,
    section_register_type_from_heading,
)
from .ocr import OCRBackend, get_ocr_backend, ocr_tables_to_row_dicts
from .security import (
    HAS_PDFPLUMBER,
    MAX_PDF_PAGES,
    ExtractionError,
    _pdf_errors,
    _read_document_data,
    pdfplumber,
)

_TEXT_TYPE_TOKEN_RE = re.compile(
    r"^(?:[UISF](?:8|16|32|64)(?:_(?:W|B|WB))?|U?INT(?:8|16|32|64)|SINT(?:16|32)|"
    r"FLOAT(?:32|64)?|DOUBLE|BOOL(?:EAN)?|BIT(?:S|MAP)?|STR(?:ING)?\d*|ASCII)$",
    re.IGNORECASE,
)
_TEXT_RW_MULTI_RE = re.compile(r"^(?:RO|RW|WO|R/W|READ(?:/WRITE)?|WRITE)$", re.IGNORECASE)
_TEXT_RW_SINGLE_RE = re.compile(r"^(?:R|W)$", re.IGNORECASE)
_TEXT_KNOWN_UNIT_RE = re.compile(
    r"^(?:V|mV|kV|A|mA|kA|W|mW|kW|MW|Wh|kWh|MWh|VA|kVA|MVA|var|kvar|Hz|mHz|"
    r"\u00b0C|\u00b0F|degC|degF|%|%RH|ohm|\u03a9|k\u03a9|W/m\u00b2|W/m2|m/s|km/h|hPa|Pa|bar|ppm|rpm|Ah|dB|s|ms|min|h)$",
    re.IGNORECASE,
)
_TEXT_ADDR_TOKEN_RE = re.compile(
    r"^(?:\d{1,6}|0x[0-9a-fA-F]{1,8}|[0-9a-fA-F]{1,4}h|\d{1,6}[-~]\d{1,6})$",
    re.IGNORECASE,
)
_TEXT_SPLIT_RE = re.compile(r"\t+|\s{2,}")


def _extract_borderless_text_table(target_pages: Sequence[Any]) -> list[dict[str, Any]]:
    """Recover register rows from borderless PDF text lines when table extraction yields none."""
    re_hukseflux = re.compile(r"^(\d{1,5}|0x[0-9a-fA-F]+)\s+(\d{1,2})\s+([A-Za-z0-9_]+)\s+(.+)$")
    text_rows: list[dict[str, Any]] = []
    current_reg_type: str | None = None

    for page in target_pages:
        extract_text_fn = getattr(page, "extract_text", None)
        if not callable(extract_text_fn):
            continue
        text = extract_text_fn()
        if not text:
            continue
        for raw_line in text.splitlines():
            line = raw_line.strip()
            if not line:
                continue
            if len(line) <= 100 and not _TEXT_ADDR_TOKEN_RE.match(line.split()[0]):
                sec_fc = _section_register_type(line)
                if sec_fc:
                    current_reg_type = sec_fc
                    continue

            parts = [p.strip() for p in _TEXT_SPLIT_RE.split(line) if p.strip()]
            if 3 <= len(parts) <= 8 and _TEXT_ADDR_TOKEN_RE.match(parts[0]):
                type_idx = next(
                    (
                        i
                        for i, tok in enumerate(parts[1:], start=1)
                        if _TEXT_TYPE_TOKEN_RE.match(tok)
                    ),
                    None,
                )
                if type_idx is not None:
                    row: dict[str, Any] = {"Address": parts[0], "Type": parts[type_idx]}
                    if current_reg_type:
                        row["RegisterType"] = current_reg_type

                    remaining = [tok for i, tok in enumerate(parts[1:], start=1) if i != type_idx]
                    has_explicit_rw = any(_TEXT_RW_MULTI_RE.match(tok) for tok in remaining)
                    has_expr_scale = any(
                        re.fullmatch(
                            r"(?:[x*\u00d7/]\s*\d+(?:\.\d+)?|\d+\.\d+|10\^-?\d+)",
                            tok,
                            re.IGNORECASE,
                        )
                        for tok in remaining
                    )
                    name_candidates: list[str] = []
                    for tok in remaining:
                        if "ReadWrite" not in row and _TEXT_RW_MULTI_RE.match(tok):
                            row["ReadWrite"] = tok
                        elif (
                            "Unit" not in row
                            and _TEXT_KNOWN_UNIT_RE.match(tok)
                            and len(name_candidates) >= 1
                        ):
                            row["Unit"] = tok
                        elif (
                            "ReadWrite" not in row
                            and not has_explicit_rw
                            and _TEXT_RW_SINGLE_RE.match(tok)
                        ):
                            row["ReadWrite"] = tok
                        elif "Factor" not in row and (
                            re.fullmatch(
                                r"(?:[x*\u00d7/]\s*\d+(?:\.\d+)?|\d+\.\d+|10\^-?\d+)",
                                tok,
                                re.IGNORECASE,
                            )
                            or (
                                not has_expr_scale
                                and re.fullmatch(r"\d+", tok)
                                and len(name_candidates) >= 1
                            )
                        ):
                            row["Factor"] = tok
                        elif (
                            "Unit" not in row
                            and len(tok) <= 6
                            and not tok.isdigit()
                            and len(name_candidates) >= 1
                        ):
                            row["Unit"] = tok
                        else:
                            name_candidates.append(tok)

                    if name_candidates:
                        row["Name"] = max(name_candidates, key=len)
                        text_rows.append(row)
                        continue

            m_huk = re_hukseflux.match(line)
            if m_huk and _TEXT_TYPE_TOKEN_RE.match(m_huk.group(3)):
                addr, length, dtype, name = m_huk.groups()
                row = {
                    "Address": addr,
                    "Length": length,
                    "Type": dtype,
                    "Name": name,
                }
                if current_reg_type:
                    row["RegisterType"] = current_reg_type
                text_rows.append(row)

    return text_rows


def _find_address_col_index(headers: Sequence[str]) -> int | None:
    addr_aliases = {p.casefold() for p in COLUMN_MAPPING["Address"]}
    addr_clean_aliases = {RE_CLEAN_WHITESPACE.sub("", p) for p in addr_aliases}
    for idx, h in enumerate(headers):
        h_low = h.casefold().strip()
        h_clean = RE_CLEAN_WHITESPACE.sub("", h_low)
        if not h_low:
            continue
        if h_low in addr_aliases or h_clean in addr_clean_aliases:
            return idx
    for idx, h in enumerate(headers):
        h_low = h.casefold().strip()
        if (
            any(p in h_low for p in ("address", "addr", "adresse", "register", "registre"))
            and not any(ind in h_low for ind in NAME_INDICATOR_TERMS)
            and not any(t in h_low for t in NON_ADDRESS_COLUMN_TERMS)
        ):
            return idx
    return None


def _matches_last_headers_signature(
    table: list[list[Any]],
    last_headers: list[str],
    *,
    start_row: int = 0,
) -> bool:
    """Verify that a headerless continuation table matches the column signature of last_headers."""
    if not last_headers or not table or start_row >= len(table):
        return False
    cols_count = len(table[start_row])
    if cols_count != len(last_headers):
        return False
    addr_idx = _find_address_col_index(last_headers)
    if addr_idx is None:
        return True
    candidate_indices = [i for i in (addr_idx, addr_idx - 1, addr_idx + 1) if 0 <= i < cols_count]
    for row in table[start_row : start_row + 6]:
        for c_i in candidate_indices:
            if c_i >= len(row) or not row[c_i]:
                continue
            cleaned = RE_CLEAN_WHITESPACE.sub("", str(row[c_i]).strip())
            if cleaned and (
                RE_FIRST_ADDR_CANDIDATE.match(cleaned)
                or RE_HEX_OR_DEC.match(cleaned)
                or RE_ADDR_RANGE.match(cleaned)
            ):
                return True
    return False


def extract_from_pdf(
    filepath: str,
    pages: int | list[int | str] | str | None = None,
    *,
    has_pdfplumber: bool | None = None,
    pdfplumber_mod: Any = None,
    enable_ocr: bool = False,
    ocr_backend: OCRBackend | None = None,
    report_fn: Callable[[int, str, str, str], None] | None = None,
) -> Iterator[Iterator[dict[str, Any]]]:
    """
    Extracts register tables from a PDF document.

    Features:
        - Filters out metadata boxes and serial communication parameter tables.
        - Merges multiline headers across table splits.
        - Carries forward headers across consecutive page table continuations.
        - Corrects header alignment shifts between label and value columns.

    Args:
        filepath: Path to the PDF document.
        pages: Optional page numbers (1-indexed) as integer, list, or comma-separated string.

    Yields:
        Iterator[dict[str, Any]]: Generator yielding dictionary rows for each table.
    """
    use_pdfplumber = HAS_PDFPLUMBER if has_pdfplumber is None else has_pdfplumber
    pdf_mod = pdfplumber if pdfplumber_mod is None else pdfplumber_mod
    plumber = pdf_mod
    if not use_pdfplumber or plumber is None:
        logging.error("pdfplumber is required for PDF extraction.")
        return iter([])

    if not os.path.exists(filepath):
        logging.error(f"PDF file not found: {filepath}")
        return iter([])

    def pdf_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
        assert plumber is not None
        ext_mod = sys.modules.get("DefFileGenerator.extractor")
        max_pdf_pages = int(
            getattr(ext_mod, "MAX_PDF_PAGES", MAX_PDF_PAGES)
            if ext_mod is not None
            else MAX_PDF_PAGES
        )
        yielded_tables = 0
        try:
            pdf_bytes = _read_document_data(filepath)
            pdf_stream = io.BytesIO(pdf_bytes)
            with plumber.open(pdf_stream) as pdf:
                target_pages = []
                selected_page_numbers: list[int] = []
                if len(pdf.pages) > max_pdf_pages:
                    raise ExtractionError(f"PDF page limit of {max_pdf_pages} exceeded.")
                if pages is None:
                    target_pages = list(pdf.pages)
                    selected_page_numbers = list(range(1, len(pdf.pages) + 1))
                else:
                    raw_requested = pages if isinstance(pages, list) else [pages]
                    requested: list[str | int] = []
                    if isinstance(pages, str):
                        if len(pages) > max_pdf_pages * 24:
                            raise ExtractionError("PDF page limit exceeded by selection.")
                        raw_requested = [p.strip() for p in pages.split(",") if p.strip()]

                    for item in raw_requested:
                        if len(requested) >= max_pdf_pages:
                            raise ExtractionError("PDF page limit exceeded by selection.")
                        if isinstance(item, str) and "-" in item and not item.startswith("-"):
                            parts = item.split("-")
                            if (
                                len(parts) == 2
                                and parts[0].strip().isdigit()
                                and parts[1].strip().isdigit()
                            ):
                                start_p = int(parts[0].strip())
                                end_p = int(parts[1].strip())
                                if abs(end_p - start_p) + 1 > max_pdf_pages - len(requested):
                                    raise ExtractionError("PDF page limit exceeded by range.")
                                step = 1 if start_p <= end_p else -1
                                requested.extend(range(start_p, end_p + step, step))
                            else:
                                requested.append(item)
                        else:
                            requested.append(item)

                    for p in requested:
                        try:
                            idx = int(p) - 1
                            if 0 <= idx < len(pdf.pages):
                                target_pages.append(pdf.pages[idx])
                                selected_page_numbers.append(idx + 1)
                            else:
                                logging.warning(f"Page {p} is out of range (1-{len(pdf.pages)})")
                        except (ValueError, TypeError):
                            logging.warning(f"Invalid page reference: {p}")

                last_headers: list[str] | None = None
                current_page_reg_type: str | None = None
                all_footnotes: dict[str, str] = {}
                total_text_chars = 0
                saw_text_probe = False

                for page in target_pages:
                    page_headings: list[str] = []
                    extract_text_fn = getattr(page, "extract_text", None)
                    if callable(extract_text_fn):
                        raw_page_text = extract_text_fn()
                        if isinstance(raw_page_text, str):
                            saw_text_probe = True
                            total_text_chars += len(raw_page_text.strip())
                            page_lines = raw_page_text.splitlines()
                            page_notes = extract_footnote_definitions(page_lines)
                            for k, v in page_notes.items():
                                all_footnotes[k] = v
                            for line in page_lines:
                                sline = line.strip()
                                if sline and len(sline) <= 100:
                                    sec_fc = _section_register_type(sline)
                                    if sec_fc:
                                        page_headings.append(sec_fc)
                                        current_page_reg_type = sec_fc

                    tables = page.extract_tables()
                    if not tables:
                        try:
                            candidate_tables = page.extract_tables(
                                table_settings={
                                    "vertical_strategy": "text",
                                    "horizontal_strategy": "text",
                                }
                            )
                        except TypeError:
                            candidate_tables = []
                        tables = [
                            tbl
                            for tbl in (candidate_tables or [])
                            if tbl
                            and len(tbl) >= 2
                            and len(tbl[0]) >= 3
                            and (
                                any(
                                    sum(
                                        1
                                        for c in r
                                        if c
                                        and any(k in str(c).lower() for k in MODBUS_HEADER_KEYWORDS)
                                    )
                                    >= 2
                                    for r in tbl[:4]
                                )
                                or sum(
                                    1
                                    for r in tbl
                                    if any(
                                        c
                                        and any(ch.isascii() and ch.isdigit() for ch in str(c))
                                        and RE_FIRST_ADDR_CANDIDATE.match(
                                            RE_CLEAN_WHITESPACE.sub("", str(c).strip())
                                        )
                                        for c in r
                                    )
                                )
                                >= 2
                            )
                        ]
                    for tbl_idx, table in enumerate(tables):
                        if not table:
                            continue

                        # Skip metadata header/footer boxes (document revision/author blocks)
                        if len(table) <= 3:
                            text_meta = " ".join(str(c) for row in table for c in row if c).lower()
                            if any(k in text_meta for k in PDF_METADATA_KEYWORDS):
                                continue

                        # Skip serial communication / port configuration tables (2 columns)
                        if len(table[0]) <= 2:
                            text_comm = " ".join(str(c) for row in table for c in row if c).lower()
                            if any(k in text_comm for k in PDF_COMM_KEYWORDS):
                                continue

                        # Skip mapping overview / routing tables (e.g. map_reg_start / map_reg_end)
                        header_cells = " ".join(str(c) for c in table[0] if c).lower()
                        if "map_reg_start" in header_cells and "map_reg_end" in header_cells:
                            continue

                        # Skip informational cross-reference tables (e.g. "Reference SD630 meter register from...")
                        if len(table) <= 4:
                            full_table_text = " ".join(
                                str(c) for row in table for c in row if c
                            ).lower()
                            if (
                                "reference" in full_table_text
                                and "register from" in full_table_text
                            ):
                                continue

                        if page_headings:
                            if len(set(page_headings)) == 1:
                                table_reg_type: str | None = page_headings[0]
                            elif tbl_idx < len(page_headings):
                                table_reg_type = page_headings[tbl_idx]
                            else:
                                table_reg_type = current_page_reg_type
                        else:
                            table_reg_type = current_page_reg_type

                        def table_generator(
                            current_table: list[list[Any]] = table,
                            inherited_fc: str | None = table_reg_type,
                            footnotes_items: tuple[tuple[str, str], ...] = tuple(
                                all_footnotes.items()
                            ),
                        ) -> Iterator[dict[str, Any]]:
                            nonlocal last_headers, current_page_reg_type
                            footnotes_snapshot = dict(footnotes_items)

                            # Trim uniform trailing empty column if it causes a 1-col mismatch on continuations.
                            if (
                                last_headers
                                and current_table
                                and len(current_table[0]) == len(last_headers) + 1
                                and all(
                                    len(r) == len(last_headers) + 1
                                    and not (r[-1] and str(r[-1]).strip())
                                    for r in current_table
                                )
                            ):
                                current_table = [r[:-1] for r in current_table]

                            # Scan first 8 rows to find the first candidate address
                            first_addr_idx = None
                            for idx, r in enumerate(current_table[:8]):
                                if any(
                                    c
                                    and RE_FIRST_ADDR_CANDIDATE.match(
                                        RE_CLEAN_WHITESPACE.sub("", str(c).strip())
                                    )
                                    for c in r
                                ):
                                    first_addr_idx = idx
                                    break

                            best_idx = 0
                            best_score = 0
                            max_scan = (
                                first_addr_idx
                                if first_addr_idx is not None
                                else min(4, len(current_table))
                            )
                            if max_scan > 0:
                                for idx, r in enumerate(current_table[:max_scan]):
                                    if not r:
                                        continue
                                    non_empty_cells = [
                                        str(c).strip().lower() for c in r if c and str(c).strip()
                                    ]
                                    if len(non_empty_cells) >= 4 and len(set(non_empty_cells)) <= 2:
                                        continue
                                    score = 0
                                    for c in r:
                                        if not c:
                                            continue
                                        c_str = str(c).lower().strip()
                                        c_clean = "".join(c_str.split())
                                        for k in MODBUS_HEADER_KEYWORDS:
                                            if k == "format" and "information" in c_str:
                                                continue
                                            if k in c_str or k in c_clean:
                                                score += 1
                                                break
                                    if score > best_score:
                                        best_score = score
                                        best_idx = idx

                            cols_count = len(current_table[0])
                            continuation_banner_fc: str | None = None
                            continuation_start = 0
                            if best_score < 2 and first_addr_idx == 1 and len(current_table) >= 2:
                                pre_cells = [
                                    str(c).strip() for c in current_table[0] if c and str(c).strip()
                                ]
                                pre_unique = list(dict.fromkeys(pre_cells))
                                if len(pre_unique) <= 2:
                                    pre_fc = section_register_type_from_heading(
                                        " ".join(pre_unique)
                                    )
                                    if pre_fc:
                                        continuation_banner_fc = pre_fc
                                        continuation_start = 1

                            if best_score >= 2:
                                header_end = (
                                    first_addr_idx
                                    if (first_addr_idx is not None and first_addr_idx > best_idx)
                                    else best_idx + 1
                                )
                                combined_headers = []
                                for c_i in range(cols_count):
                                    parts = []
                                    for r_i in range(best_idx, header_end):
                                        if c_i >= len(current_table[r_i]):
                                            continue
                                        cell_val = current_table[r_i][c_i]
                                        if cell_val:
                                            text_cell = str(cell_val).replace("\n", " ").strip()
                                            if not (
                                                "block" in text_cell.lower()
                                                and "element" in text_cell.lower()
                                            ):
                                                parts.append(text_cell)
                                    combined_headers.append(" ".join(parts).strip())
                                data_rows = current_table[header_end:]
                            elif (
                                last_headers
                                and len(last_headers) == cols_count
                                and first_addr_idx in {0, continuation_start}
                                and _matches_last_headers_signature(
                                    current_table, last_headers, start_row=continuation_start
                                )
                            ):
                                combined_headers = list(last_headers)
                                data_rows = current_table[continuation_start:]
                                if continuation_banner_fc:
                                    inherited_fc = continuation_banner_fc
                                    current_page_reg_type = continuation_banner_fc
                            else:
                                inferred = infer_table_columns(current_table)
                                if inferred:
                                    combined_headers = inferred
                                    data_rows = current_table
                                else:
                                    combined_headers = [
                                        str(c).replace("\n", " ").strip() if c else ""
                                        for c in current_table[0]
                                    ]
                                    data_rows = current_table[1:]

                            # Header alignment shift correction
                            for c_i in range(len(combined_headers) - 1):
                                if not combined_headers[c_i] and combined_headers[c_i + 1]:
                                    c_i_has_data = any(
                                        row[c_i] and str(row[c_i]).strip()
                                        for row in data_rows
                                        if len(row) > c_i
                                    )
                                    c_next_no_data = not any(
                                        row[c_i + 1] and str(row[c_i + 1]).strip()
                                        for row in data_rows
                                        if len(row) > c_i + 1
                                    )
                                    if c_i_has_data and c_next_no_data:
                                        combined_headers[c_i] = combined_headers[c_i + 1]
                                        combined_headers[c_i + 1] = ""
                                # Right-shift correction: when a Name/Description header is placed over the Address column
                                elif combined_headers[c_i] and not combined_headers[c_i + 1]:
                                    c_i_low = combined_headers[c_i].lower()
                                    if any(term in c_i_low for term in NAME_INDICATOR_TERMS):
                                        c_i_is_addr = any(
                                            row[c_i]
                                            and (
                                                str(row[c_i]).strip().isdigit()
                                                or RE_HEX_OR_DEC.match(
                                                    RE_CLEAN_WHITESPACE.sub(
                                                        "", str(row[c_i]).strip()
                                                    )
                                                )
                                                or RE_ADDR_RANGE.match(
                                                    RE_CLEAN_WHITESPACE.sub(
                                                        "", str(row[c_i]).strip()
                                                    )
                                                )
                                            )
                                            for row in data_rows
                                            if len(row) > c_i
                                        )
                                        c_next_is_name = any(
                                            row[c_i + 1]
                                            and len(str(row[c_i + 1]).strip()) > 3
                                            and not str(row[c_i + 1]).strip().isdigit()
                                            for row in data_rows
                                            if len(row) > c_i + 1
                                        )
                                        if c_i_is_addr and c_next_is_name:
                                            combined_headers[c_i + 1] = combined_headers[c_i]
                                            combined_headers[c_i] = "Address"

                            # Ensure column names are unique to avoid key collision overwrites
                            unique_headers = []
                            counts: dict[str, int] = {}
                            for h in combined_headers:
                                base = h if h else "col"
                                counts[base] = counts.get(base, 0) + 1
                                if counts[base] == 1:
                                    unique_headers.append(base)
                                else:
                                    unique_headers.append(f"{base}_{counts[base]}")

                            if best_score >= 2:
                                last_headers = unique_headers

                            current_active_headers = list(unique_headers)
                            reg_aliases = tuple(COLUMN_MAPPING["RegisterType"])
                            active_fc = inherited_fc
                            for row in data_rows:
                                if not any(row):
                                    continue
                                row_non_empty = [
                                    str(c).strip() for c in row if c and str(c).strip()
                                ]
                                row_unique = list(dict.fromkeys(row_non_empty))
                                if len(row_unique) == 1 and not RE_FIRST_ADDR_CANDIDATE.fullmatch(
                                    RE_CLEAN_WHITESPACE.sub("", row_unique[0])
                                ):
                                    banner_fc = section_register_type_from_heading(row_unique[0])
                                    if banner_fc:
                                        active_fc = banner_fc
                                        current_page_reg_type = banner_fc
                                        continue
                                if is_secondary_header_row(row):
                                    new_headers = [
                                        str(h).replace("\n", " ").strip() if h is not None else ""
                                        for h in row
                                    ]
                                    unique_new = []
                                    c_map: dict[str, int] = {}
                                    for h in new_headers:
                                        base = h if h else "col"
                                        c_map[base] = c_map.get(base, 0) + 1
                                        unique_new.append(
                                            base if c_map[base] == 1 else f"{base}_{c_map[base]}"
                                        )
                                    current_active_headers = unique_new
                                    continue

                                row_dict = {}
                                for i, cell in enumerate(row):
                                    if i < len(current_active_headers):
                                        row_dict[current_active_headers[i]] = (
                                            str(cell).replace("\n", " ").strip() if cell else ""
                                        )
                                # Coalesce fragmented address columns:
                                # If an address column exists and its value in this row is empty,
                                # inspect adjacent unlabelled ("col", "col_2", etc.) or empty header columns for numeric address tokens.
                                addr_col_key = None
                                addr_col_idx = None
                                for h_i, h_val in enumerate(current_active_headers):
                                    h_clean = RE_CLEAN_WHITESPACE.sub("", h_val.lower())
                                    if h_clean in (
                                        "address",
                                        "addr",
                                        "modbuspar.",
                                        "modbuspar",
                                        "modbusserialaddress",
                                    ) or h_val.lower() in (
                                        "address",
                                        "addr",
                                        "adresse",
                                        "modbus par.",
                                        "modbus par",
                                        "modbus serial address",
                                    ):
                                        addr_col_key = h_val
                                        addr_col_idx = h_i
                                        break

                                if addr_col_key and addr_col_idx is not None:
                                    curr_addr = row_dict.get(addr_col_key, "").strip()
                                    if not curr_addr:
                                        for cand_idx in (addr_col_idx - 1, addr_col_idx + 1):
                                            if 0 <= cand_idx < len(row) and cand_idx < len(
                                                current_active_headers
                                            ):
                                                cand_hdr = current_active_headers[cand_idx]
                                                if cand_hdr.startswith("col") or cand_hdr == "":
                                                    val_cand = (
                                                        str(row[cand_idx]).strip()
                                                        if row[cand_idx]
                                                        else ""
                                                    )
                                                    val_clean = RE_CLEAN_WHITESPACE.sub(
                                                        "", val_cand
                                                    )
                                                    if (
                                                        val_clean
                                                        and (
                                                            RE_HEX_OR_DEC.match(val_clean)
                                                            or RE_ADDR_RANGE.match(val_clean)
                                                            or any(ch.isdigit() for ch in val_clean)
                                                        )
                                                        and len(val_clean) <= 25
                                                    ):
                                                        row_dict[addr_col_key] = val_cand
                                                        break
                                # Synthesize address only when NO header matches Address synonyms
                                # and genuine HighByte/LowByte headers are present.
                                addr_synonyms = tuple(
                                    p
                                    for p in COLUMN_MAPPING["Address"]
                                    if p not in COLUMN_MAPPING["HighByte"]
                                    and p not in COLUMN_MAPPING["LowByte"]
                                )
                                addr_clean_synonyms = tuple(
                                    RE_CLEAN_WHITESPACE.sub("", p) for p in addr_synonyms
                                )
                                has_addr_header = any(
                                    (
                                        h_low in addr_synonyms
                                        or h_clean in addr_clean_synonyms
                                        or (
                                            any(p in h_low for p in addr_synonyms)
                                            and not any(
                                                ind in h_low for ind in NAME_INDICATOR_TERMS
                                            )
                                            and not any(
                                                t in h_low for t in NON_ADDRESS_COLUMN_TERMS
                                            )
                                        )
                                    )
                                    for h in current_active_headers
                                    for h_low in (h.lower().strip(),)
                                    for h_clean in (RE_CLEAN_WHITESPACE.sub("", h_low),)
                                    if h_low
                                )
                                if not has_addr_header and not row_dict.get("Address"):
                                    excluded_hilo = (
                                        "limit",
                                        "alarm",
                                        "threshold",
                                        "range",
                                        "min",
                                        "max",
                                    )
                                    hi_patterns = COLUMN_MAPPING["HighByte"]
                                    hi_clean = tuple(
                                        RE_CLEAN_WHITESPACE.sub("", p) for p in hi_patterns
                                    )
                                    lo_patterns = COLUMN_MAPPING["LowByte"]
                                    lo_clean = tuple(
                                        RE_CLEAN_WHITESPACE.sub("", p) for p in lo_patterns
                                    )
                                    hi_val = None
                                    lo_val = None
                                    for k, v in list(row_dict.items()):
                                        k_low = k.lower().strip()
                                        if any(ex in k_low for ex in excluded_hilo):
                                            continue
                                        k_clean = RE_CLEAN_WHITESPACE.sub("", k_low)
                                        if k_low in hi_patterns or k_clean in hi_clean:
                                            hi_val = str(v).strip()
                                        elif k_low in lo_patterns or k_clean in lo_clean:
                                            lo_val = str(v).strip()
                                    if (
                                        hi_val
                                        and lo_val
                                        and len(hi_val) <= 2
                                        and len(lo_val) <= 2
                                        and all(c in "0123456789abcdefABCDEF" for c in hi_val)
                                        and all(c in "0123456789abcdefABCDEF" for c in lo_val)
                                    ):
                                        row_dict["Address"] = (
                                            f"0x{hi_val.zfill(2)}{lo_val.zfill(2)}"
                                        )

                                if any(v.strip() for v in row_dict.values() if v):
                                    if active_fc:
                                        if not any(
                                            (
                                                k.lower().strip() in reg_aliases
                                                or (
                                                    (
                                                        "function" in k.lower()
                                                        or "fonction" in k.lower()
                                                        or "fc" in k.lower()
                                                    )
                                                    and "name" not in k.lower()
                                                )
                                            )
                                            and str(v).strip()
                                            for k, v in row_dict.items()
                                        ):
                                            row_dict["RegisterType"] = active_fc
                                    if footnotes_snapshot:
                                        apply_footnotes_to_row(row_dict, footnotes_snapshot)
                                    yield row_dict

                        yielded_tables += 1
                        yield table_generator()

                # Fallback for borderless text-based tables
                if yielded_tables == 0:
                    text_rows = _extract_borderless_text_table(target_pages)
                    if text_rows:
                        if all_footnotes:
                            for tr in text_rows:
                                apply_footnotes_to_row(tr, all_footnotes)

                        def text_table_generator(
                            rows: list[dict[str, Any]] = text_rows,
                        ) -> Iterator[dict[str, Any]]:
                            yield from rows

                        yielded_tables += 1
                        yield text_table_generator()

                # Scanned raster PDF gate: 0 extractable tables/text on valid PDF pages.
                if (
                    yielded_tables == 0
                    and target_pages
                    and saw_text_probe
                    and total_text_chars < 20
                ):
                    if enable_ocr or ocr_backend is not None:
                        backend = ocr_backend if ocr_backend is not None else get_ocr_backend()
                        if backend is None or not backend.is_available():
                            msg = (
                                "E_PDF_SCANNED_OCR_REQUIRED: Scanned PDF has no extractable text or "
                                "tables and no OCR backend is available (install '.[ocr]')."
                            )
                            if report_fn is not None:
                                report_fn(1, "E_PDF_SCANNED_OCR_REQUIRED", "PDF", msg)
                            raise ExtractionError(msg, code="E_PDF_SCANNED_OCR_REQUIRED")

                        ocr_tables = backend.extract_ocr_tables(
                            pdf_bytes, pages=selected_page_numbers
                        )
                        ocr_row_tables = ocr_tables_to_row_dicts(ocr_tables)
                        if not ocr_row_tables:
                            msg = (
                                "E_PDF_SCANNED_OCR_REQUIRED: OCR backend extracted no register "
                                "tables from scanned PDF."
                            )
                            if report_fn is not None:
                                report_fn(1, "E_PDF_SCANNED_OCR_REQUIRED", "PDF", msg)
                            raise ExtractionError(msg, code="E_PDF_SCANNED_OCR_REQUIRED")

                        for ocr_rows in ocr_row_tables:

                            def ocr_table_generator(
                                rows: list[dict[str, Any]] = ocr_rows,
                            ) -> Iterator[dict[str, Any]]:
                                yield from rows

                            yielded_tables += 1
                            yield ocr_table_generator()
                    else:
                        msg = (
                            "E_PDF_SCANNED_OCR_REQUIRED: PDF contains no extractable text or "
                            "vector tables (scanned raster PDF); enable OCR or install '.[ocr]'."
                        )
                        if report_fn is not None:
                            report_fn(1, "E_PDF_SCANNED_OCR_REQUIRED", "PDF", msg)
                        raise ExtractionError(msg, code="E_PDF_SCANNED_OCR_REQUIRED")

        except ExtractionError:
            raise
        except (OSError, *_pdf_errors()) as e:  # type: ignore[misc]
            logging.error(f"File IO Error or PDF Syntax Error extracting from PDF {filepath}: {e}")
            if yielded_tables:
                raise ExtractionError(f"PDF extraction failed in {filepath}: {e}") from e
        except (ValueError, TypeError, IndexError) as e:
            logging.error(f"Error extracting from PDF {filepath}: {e}")
            if yielded_tables:
                raise ExtractionError(f"PDF extraction failed in {filepath}: {e}") from e

    return pdf_tables_generator()
