#!/usr/bin/env python3
"""DOCX (.docx) bounded OOXML register table extraction."""

from __future__ import annotations

import io
import logging
import os
import sys
import zipfile
from collections.abc import Callable, Iterator
from typing import Any

from .columns import (
    COLUMN_MAPPING,
    MODBUS_HEADER_KEYWORDS,
    RE_FIRST_ADDR_CANDIDATE,
    apply_footnotes_to_row,
    extract_footnote_definitions,
    infer_table_columns,
    is_secondary_header_row,
    section_register_type_from_heading,
)
from .security import (
    ET,
    HAS_DEFUSEDXML,
    MAX_EXCEL_ARCHIVE_BYTES,
    MAX_EXCEL_ARCHIVE_MEMBER_BYTES,
    MAX_EXCEL_SHEET_CELLS,
    MAX_HEADER_COLUMNS,
    SECURITY_EXCEPTIONS,
    XML_PARSE_ERRORS,
    ExtractionError,
    _BoundedZipStream,
    _check_excel_archive,
    _read_excel_data,
)

_MAX_GRID_SPAN = 1024


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _get_w_attr(elem: Any, local_attr: str) -> str | None:
    for k, v in elem.attrib.items():
        if _local_name(str(k)) == local_attr:
            return str(v)
    return None


def _extract_paragraph_text(p_elem: Any, *, include_footnote_refs: bool = True) -> str:
    parts: list[str] = []
    for node in p_elem.iter():
        lname = _local_name(node.tag)
        if lname == "t" and node.text:
            parts.append(node.text)
        elif lname == "tab":
            parts.append(" ")
        elif lname == "br":
            parts.append(" ")
        elif include_footnote_refs and lname == "footnoteReference":
            fid = _get_w_attr(node, "id")
            if fid and fid.isdigit() and int(fid) > 0:
                parts.append(f"[{fid}]")
    return " ".join("".join(parts).split()).strip()


def _extract_paragraph_style(p_elem: Any) -> str:
    for child in p_elem:
        if _local_name(child.tag) == "pPr":
            for sub in child:
                if _local_name(sub.tag) == "pStyle":
                    return (_get_w_attr(sub, "val") or "").strip()
    return ""


def _parse_docx_footnotes(
    archive: zipfile.ZipFile,
    *,
    et_backend: Any,
    member_limit: int,
    archive_limit: int,
) -> dict[str, str]:
    footnotes: dict[str, str] = {}
    target_name = next(
        (
            n
            for n in archive.namelist()
            if n.replace("\\", "/").lstrip("./").lower() == "word/footnotes.xml"
        ),
        None,
    )
    if target_name is None:
        return footnotes

    with archive.open(target_name) as raw_member:
        bounded = _BoundedZipStream(
            raw_member, member_limit, archive_limit, archive_limit=archive_limit
        )
        xml_bytes = bounded.read()
    try:
        root = et_backend.fromstring(xml_bytes, forbid_dtd=True)
    except SECURITY_EXCEPTIONS + XML_PARSE_ERRORS as exc:
        raise ExtractionError(f"Invalid DOCX footnotes XML: {exc}") from exc

    for elem in root.iter():
        if _local_name(elem.tag) == "footnote":
            fid = _get_w_attr(elem, "id")
            ftype = (_get_w_attr(elem, "type") or "").lower()
            if not fid or ftype in {"separator", "continuationseparator"}:
                continue
            texts = [
                _extract_paragraph_text(child, include_footnote_refs=False)
                for child in elem
                if _local_name(child.tag) == "p"
            ]
            joined = " ".join(t for t in texts if t).strip()
            if joined:
                footnotes[fid.strip()] = joined
    return footnotes


def _parse_w_tbl(tbl_elem: Any) -> list[list[str]]:
    """Extract a WordprocessingML w:tbl into a 2D grid resolving gridSpan and vMerge."""
    grid: list[list[str]] = []
    vmerge_active: list[bool] = []
    total_cells = 0

    for row_elem in tbl_elem:
        if _local_name(row_elem.tag) != "tr":
            continue
        row_cells: list[str] = []
        col_idx = 0

        for tc_elem in row_elem:
            if _local_name(tc_elem.tag) != "tc":
                continue
            grid_span = 1
            vmerge_mode: str | None = None

            for child in tc_elem:
                if _local_name(child.tag) == "tcPr":
                    for prop in child:
                        pname = _local_name(prop.tag)
                        if pname == "gridSpan":
                            raw_span = _get_w_attr(prop, "val")
                            if raw_span and raw_span.isdigit():
                                grid_span = max(1, min(int(raw_span), _MAX_GRID_SPAN))
                        elif pname == "vMerge":
                            val = _get_w_attr(prop, "val")
                            vmerge_mode = (val or "continue").lower()

            if col_idx + grid_span > MAX_HEADER_COLUMNS:
                raise ExtractionError(f"DOCX table exceeds {MAX_HEADER_COLUMNS} columns.")

            para_texts = [
                _extract_paragraph_text(child) for child in tc_elem if _local_name(child.tag) == "p"
            ]
            cell_text = " ".join(t for t in para_texts if t).strip()

            while len(vmerge_active) < col_idx + grid_span:
                vmerge_active.append(False)

            for offset in range(grid_span):
                target_col = col_idx + offset
                val_to_write = cell_text
                if (
                    vmerge_mode == "continue"
                    and not val_to_write
                    and vmerge_active[target_col]
                    and grid
                ):
                    if target_col < len(grid[-1]):
                        val_to_write = grid[-1][target_col]
                elif vmerge_mode == "restart":
                    vmerge_active[target_col] = True
                elif vmerge_mode is None:
                    vmerge_active[target_col] = False

                row_cells.append(val_to_write)
                total_cells += 1
                if total_cells > MAX_EXCEL_SHEET_CELLS:
                    raise ExtractionError(
                        f"DOCX table exceeds maximum cell limit of {MAX_EXCEL_SHEET_CELLS}."
                    )

            col_idx += grid_span

        if row_cells:
            grid.append(row_cells)

    max_cols = max((len(r) for r in grid), default=0)
    if max_cols == 0:
        return []
    return [r + [""] * (max_cols - len(r)) for r in grid]


def _docx_grid_to_dicts(
    grid: list[list[str]],
    *,
    section_fc: str | None,
    footnotes: dict[str, str],
) -> list[dict[str, Any]]:
    if not grid:
        return []

    best_idx = 0
    best_score = 0
    for idx, r in enumerate(grid[:6]):
        score = sum(1 for c in r if c and any(k in c.casefold() for k in MODBUS_HEADER_KEYWORDS))
        if score > best_score:
            best_score = score
            best_idx = idx

    active_fc = section_fc
    if best_score >= 2:
        headers = list(grid[best_idx])
        if best_idx > 0:
            prev = grid[best_idx - 1]
            for c_i in range(len(headers)):
                if not headers[c_i] and c_i < len(prev) and prev[c_i]:
                    headers[c_i] = prev[c_i]
        data_rows = grid[best_idx + 1 :]
        for pre_r in grid[:best_idx]:
            pre_fc = section_register_type_from_heading(" ".join(c for c in pre_r if c))
            if pre_fc:
                active_fc = pre_fc
    else:
        inferred = infer_table_columns([list(r) for r in grid[:15]])
        if inferred is not None:
            headers = inferred
            data_rows = grid
        else:
            headers = list(grid[0])
            data_rows = grid[1:]

    unique_headers: list[str] = []
    counts: dict[str, int] = {}
    for h in headers:
        base = h.strip() or "col"
        counts[base] = counts.get(base, 0) + 1
        unique_headers.append(base if counts[base] == 1 else f"{base}_{counts[base]}")

    reg_aliases = set(COLUMN_MAPPING["RegisterType"])
    active_headers = list(unique_headers)
    out: list[dict[str, Any]] = []

    for row in data_rows:
        non_empty = [c.strip() for c in row if c.strip()]
        if not non_empty:
            continue
        if (len(non_empty) <= 2 or len(set(non_empty)) == 1) and not any(
            RE_FIRST_ADDR_CANDIDATE.fullmatch(c) for c in non_empty
        ):
            banner_fc = section_register_type_from_heading(" ".join(dict.fromkeys(non_empty)))
            if banner_fc:
                active_fc = banner_fc
                continue

        if is_secondary_header_row(row):
            new_headers: list[str] = []
            c_map: dict[str, int] = {}
            for c in row:
                base = c.strip() or "col"
                c_map[base] = c_map.get(base, 0) + 1
                new_headers.append(base if c_map[base] == 1 else f"{base}_{c_map[base]}")
            active_headers = new_headers
            continue

        row_dict: dict[str, Any] = {
            active_headers[idx]: row[idx].strip()
            for idx in range(min(len(active_headers), len(row)))
        }
        if active_fc:
            has_fc = any(
                (
                    k.casefold().strip() in reg_aliases
                    or (
                        (
                            "function" in k.casefold()
                            or "fonction" in k.casefold()
                            or "fc" in k.casefold()
                        )
                        and "name" not in k.casefold()
                    )
                )
                and str(v).strip()
                for k, v in row_dict.items()
            )
            if not has_fc:
                row_dict["RegisterType"] = active_fc

        if footnotes:
            apply_footnotes_to_row(row_dict, footnotes)
        out.append(row_dict)

    return out


def extract_from_docx(
    filepath: str,
    *,
    has_defusedxml: bool | None = None,
    et_mod: Any = None,
    max_archive_bytes: int | None = None,
    max_member_bytes: int | None = None,
    check_archive_fn: Callable[[bytes], None] | None = None,
) -> Iterator[Iterator[dict[str, Any]]]:
    """Extract bounded register tables from a Word (.docx) OOXML document."""
    use_defusedxml = HAS_DEFUSEDXML if has_defusedxml is None else has_defusedxml
    et_backend = ET if et_mod is None else et_mod
    if not use_defusedxml or et_backend is None:
        logging.error("defusedxml is required for secure DOCX XML parsing.")
        return iter([])

    if not os.path.exists(filepath):
        logging.error(f"DOCX file not found: {filepath}")
        return iter([])

    def docx_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
        ext_mod = sys.modules.get("DefFileGenerator.extractor")
        archive_limit = (
            max_archive_bytes
            if max_archive_bytes is not None
            else int(
                getattr(ext_mod, "MAX_EXCEL_ARCHIVE_BYTES", MAX_EXCEL_ARCHIVE_BYTES)
                if ext_mod is not None
                else MAX_EXCEL_ARCHIVE_BYTES
            )
        )
        member_limit = (
            max_member_bytes
            if max_member_bytes is not None
            else int(
                getattr(ext_mod, "MAX_EXCEL_ARCHIVE_MEMBER_BYTES", MAX_EXCEL_ARCHIVE_MEMBER_BYTES)
                if ext_mod is not None
                else MAX_EXCEL_ARCHIVE_MEMBER_BYTES
            )
        )
        try:
            file_data = _read_excel_data(filepath)
        except OSError as exc:
            logging.error(f"File IO Error reading DOCX {filepath}: {exc}")
            return

        try:
            if check_archive_fn is not None:
                check_archive_fn(file_data)
            else:
                _check_excel_archive(
                    file_data,
                    max_archive_bytes=archive_limit,
                    max_member_bytes=member_limit,
                    max_sheet_cells=MAX_EXCEL_SHEET_CELLS,
                    has_defusedxml=use_defusedxml,
                    et_mod=et_backend,
                )
        except zipfile.BadZipFile as exc:
            raise ExtractionError(f"Invalid DOCX OOXML archive {filepath}: {exc}") from exc

        with zipfile.ZipFile(io.BytesIO(file_data)) as archive:
            doc_member = next(
                (
                    n
                    for n in archive.namelist()
                    if n.replace("\\", "/").lstrip("./").lower() == "word/document.xml"
                ),
                None,
            )
            if doc_member is None:
                raise ExtractionError("DOCX archive is missing word/document.xml.")

            with archive.open(doc_member) as raw_doc:
                bounded = _BoundedZipStream(
                    raw_doc,
                    member_limit,
                    archive_limit,
                    archive_limit=archive_limit,
                )
                doc_bytes = bounded.read()

            try:
                root = et_backend.fromstring(doc_bytes, forbid_dtd=True)
            except SECURITY_EXCEPTIONS + XML_PARSE_ERRORS as exc:
                raise ExtractionError(f"Invalid DOCX document.xml: {exc}") from exc

            footnotes = _parse_docx_footnotes(
                archive,
                et_backend=et_backend,
                member_limit=member_limit,
                archive_limit=archive_limit,
            )

        body = next((child for child in root if _local_name(child.tag) == "body"), root)
        para_lines: list[str] = []
        for elem in body:
            if _local_name(elem.tag) == "p":
                txt = _extract_paragraph_text(elem, include_footnote_refs=False)
                if txt:
                    para_lines.append(txt)
        inline_footnotes = extract_footnote_definitions(para_lines)
        for k, v in inline_footnotes.items():
            footnotes.setdefault(k, v)

        current_fc: str | None = None
        for elem in body:
            lname = _local_name(elem.tag)
            if lname == "p":
                txt = _extract_paragraph_text(elem, include_footnote_refs=False)
                if not txt:
                    continue
                style = _extract_paragraph_style(elem).lower()
                is_heading = (
                    "heading" in style
                    or "titre" in style
                    or style in {"title", "subtitle"}
                    or len(txt) <= 100
                )
                if is_heading:
                    sec_fc = section_register_type_from_heading(txt)
                    if sec_fc:
                        current_fc = sec_fc
            elif lname == "tbl":
                grid = _parse_w_tbl(elem)
                rows = _docx_grid_to_dicts(
                    grid,
                    section_fc=current_fc,
                    footnotes=footnotes,
                )
                if rows:

                    def _tbl_gen(items: list[dict[str, Any]] = rows) -> Iterator[dict[str, Any]]:
                        yield from items

                    yield _tbl_gen()

    return docx_tables_generator()
