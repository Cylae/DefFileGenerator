#!/usr/bin/env python3
"""Excel (.xlsx, .xlsm, .xls) bounded register extraction."""

from __future__ import annotations

import io
import logging
import os
import re
import zipfile
from collections.abc import Callable, Iterator, Sequence
from typing import Any

from .columns import (
    COLUMN_MAPPING,
    MODBUS_HEADER_KEYWORDS,
    RE_FIRST_ADDR_CANDIDATE,
    _section_register_type,
    apply_footnotes_to_row,
    extract_footnote_definitions,
    infer_table_columns,
    is_secondary_header_row,
)
from .security import (
    HAS_OPENPYXL,
    MAX_EXCEL_SHEET_CELLS,
    ExtractionError,
    _check_excel_archive,
    _read_excel_data,
    openpyxl,
    xlrd,
)


def evaluate_formula_cell(val: Any, evaluated_rows: list[list[Any]]) -> Any:
    """
    Evaluates simple formulas embedded in spreadsheet cells (e.g. from openpyxl without cached values).
    Supports:
        - HEX2DEC formulas: =HEX2DEC("7530") -> 30000
        - Constant arithmetic: =40001+1 -> 40002
        - Arithmetic on previously read cells: =A2+1 -> value of A2 + 1
        - Quoted strings: ="Voltage" -> "Voltage"
    """
    if not isinstance(val, str) or not val.startswith("="):
        return val
    expr = val[1:].strip()
    m_hex = re.match(r"^HEX2DEC\s*\(\s*[\"']?([0-9a-fA-F]+)[\"']?\s*\)$", expr, re.IGNORECASE)
    if m_hex:
        try:
            return int(m_hex.group(1), 16)
        except ValueError:
            pass
    m_ref = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})", expr)
    if m_ref:
        column = 0
        for letter in m_ref[1].upper():
            column = column * 26 + ord(letter) - ord("A") + 1
        row_idx = int(m_ref[2]) - 1
        col_idx = column - 1
        if 0 <= row_idx < len(evaluated_rows) and 0 <= col_idx < len(evaluated_rows[row_idx]):
            referenced = evaluated_rows[row_idx][col_idx]
            if referenced is not None:
                return referenced
        return val
    m_rel = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})\s*([+-])\s*(\d+)", expr)
    if m_rel:
        column = 0
        for letter in m_rel[1].upper():
            column = column * 26 + ord(letter) - ord("A") + 1
        try:
            referenced = evaluated_rows[int(m_rel[2]) - 1][column - 1]
            if referenced is None or str(referenced).strip() == "":
                base = 0
            else:
                ref_s = str(referenced).strip()
                if ref_s.isascii() and ref_s.isdigit():
                    base = int(ref_s, 10)
                elif ref_s.lower().endswith("h") and all(
                    c in "0123456789abcdefABCDEF" for c in ref_s[:-1]
                ):
                    base = int(ref_s[:-1], 16)
                else:
                    base = int(ref_s, 0)
            delta = int(m_rel[4])
            return base + delta if m_rel[3] == "+" else base - delta
        except (ValueError, IndexError) as exc:
            raise ExtractionError("Unresolved Excel arithmetic formula reference.") from exc
    m_arith = re.match(r"^(\d+)\s*([+-])\s*(\d+)$", expr)
    if m_arith:
        base = int(m_arith.group(1))
        delta = int(m_arith.group(3))
        return base + delta if m_arith.group(2) == "+" else base - delta
    m_str = re.match(r"^[\"'](.*)[\"']$", expr)
    if m_str:
        return m_str.group(1)
    return val


def process_sheet_rows(
    rows: Sequence[Sequence[Any]], *, sheet_name: str = ""
) -> Iterator[dict[str, Any]]:
    """
    Processes raw extracted worksheet rows into dictionary rows with header detection,
    function code recognition, and secondary header filtering.
    """
    if not rows:
        return

    # Normalize float representations of integers (e.g. 1.0 -> 1) from openpyxl / xlrd
    # and evaluate simple formula strings
    evaluated_rows: list[list[Any]] = []
    for r in rows:
        new_r: list[Any] = []
        evaluated_rows.append(new_r)
        for c in r:
            c_eval = evaluate_formula_cell(c, evaluated_rows)
            if isinstance(c_eval, float) and c_eval.is_integer():
                new_r.append(int(c_eval))
            else:
                new_r.append(c_eval)
    rows = evaluated_rows

    # Smart header detection: check up to first 15 rows for known Modbus columns
    best_idx = 0
    best_score = 0
    for idx, r in enumerate(rows[:15]):
        if not r:
            continue
        non_empty_vals = [str(c).strip() for c in r if c is not None and str(c).strip()]
        if len(non_empty_vals) > 1 and len(set(non_empty_vals)) <= 1:
            continue
        score = sum(
            1
            for c in r
            if c is not None and any(k in str(c).lower() for k in MODBUS_HEADER_KEYWORDS)
        )
        if score > best_score:
            best_score = score
            best_idx = idx

    if best_score >= 2:
        header_row = list(rows[best_idx])
        # If compound header row (e.g. category row above subheaders), fill empty header cells from previous row
        if best_idx > 0:
            prev_row = rows[best_idx - 1]
            prev_text = " ".join(
                str(c) for c in prev_row if c is not None and str(c).strip()
            ).lower()
            if not any(
                k in prev_text
                for k in ("function code", "code fonction", "registre", "register type")
            ):
                for c_idx in range(len(header_row)):
                    if (
                        header_row[c_idx] is None or str(header_row[c_idx]).strip() == ""
                    ) and c_idx < len(prev_row):
                        if prev_row[c_idx] is not None and str(prev_row[c_idx]).strip():
                            header_row[c_idx] = prev_row[c_idx]
        data_rows = rows[best_idx + 1 :]
    else:
        first_non_empty = 0
        for idx, r in enumerate(rows):
            if any(cell is not None and str(cell).strip() for cell in r):
                first_non_empty = idx
                break
        header_row = rows[first_non_empty]
        data_rows = rows[first_non_empty + 1 :]

        # Infer from row samples when explicit header is absent
        inferred = infer_table_columns(
            [list(r) for r in rows[first_non_empty : first_non_empty + 15]]
        )
        if inferred is not None:
            header_row = inferred
            data_rows = rows[first_non_empty:]

    raw_headers = [str(h).strip() if h is not None else "" for h in header_row]
    headers: list[str] = []
    header_counts: dict[str, int] = {}
    for h in raw_headers:
        if not h:
            headers.append("")
            continue
        key = h.casefold()
        header_counts[key] = header_counts.get(key, 0) + 1
        headers.append(h if header_counts[key] == 1 else f"{h}_{header_counts[key]}")
    current_reg_type = _section_register_type(sheet_name) or ""
    for pre_row in rows[:best_idx]:
        pre_text = " ".join(str(c) for c in pre_row if c is not None)
        current_reg_type = _section_register_type(pre_text) or current_reg_type

    candidate_note_lines: list[str] = []
    for r in rows:
        non_empty_cells = [str(c).strip() for c in r if c is not None and str(c).strip()]
        unique_cells = list(dict.fromkeys(non_empty_cells))
        if len(unique_cells) == 1:
            candidate_note_lines.append(unique_cells[0])
        elif len(unique_cells) == 2 and len(unique_cells[0]) <= 8:
            candidate_note_lines.append(f"{unique_cells[0]} {unique_cells[1]}")
    footnotes = extract_footnote_definitions(candidate_note_lines)

    for row in data_rows:
        row_non_empty = [str(c).strip() for c in row if c is not None and str(c).strip()]
        if not row_non_empty:
            continue
        unique_non_empty = list(dict.fromkeys(row_non_empty))
        if len(unique_non_empty) <= 2 and not any(
            RE_FIRST_ADDR_CANDIDATE.fullmatch(c) for c in unique_non_empty
        ):
            banner_text = " ".join(unique_non_empty)
            sec_fc = _section_register_type(banner_text)
            if sec_fc:
                current_reg_type = sec_fc
                if len(unique_non_empty) == 1 and len(row_non_empty) > 2:
                    continue

        if len(unique_non_empty) == 1 and extract_footnote_definitions([unique_non_empty[0]]):
            continue

        # Check if this row is a secondary table header row
        if is_secondary_header_row(row):
            new_headers = [str(h).strip() if h is not None else "" for h in row]
            # Preserve prior non-empty column headers if the secondary row left that cell blank
            for h_idx in range(min(len(headers), len(new_headers))):
                if not new_headers[h_idx] and headers[h_idx]:
                    new_headers[h_idx] = headers[h_idx]
            headers = new_headers
            continue

        row_dict = {
            headers[i]: cell for i, cell in enumerate(row) if i < len(headers) and headers[i]
        }
        if current_reg_type:
            # A synthesized RegisterType would mask an explicit FC alias in map_and_clean.
            code_key = next(
                (
                    k
                    for k in row_dict
                    if k.casefold() in COLUMN_MAPPING["RegisterType"]
                    or (
                        (
                            "function" in k.casefold()
                            or "fonction" in k.casefold()
                            or "fc" in k.casefold()
                        )
                        and "name" not in k.casefold()
                    )
                ),
                "RegisterType",
            )
            if row_dict.get(code_key) is None or str(row_dict.get(code_key)).strip() == "":
                row_dict[code_key] = current_reg_type
        if footnotes:
            apply_footnotes_to_row(row_dict, footnotes)
        yield row_dict


def iter_excel_sheets(
    filepath: str,
    sheet_name: str | None = None,
    *,
    has_openpyxl: bool | None = None,
    openpyxl_mod: Any = None,
    xlrd_mod: Any = None,
    max_sheet_cells: int | None = None,
    max_archive_bytes: int | None = None,
    max_member_bytes: int | None = None,
    has_defusedxml: bool | None = None,
    et_mod: Any = None,
    check_archive_fn: Callable[[bytes], None] | None = None,
) -> Iterator[tuple[str, Iterator[dict[str, Any]]]]:
    """
    Internal workbook reader yielding ``(sheet_name, rows_iterator)`` pairs while
    opening and validating the Excel archive once per workbook.
    """
    use_openpyxl = HAS_OPENPYXL if has_openpyxl is None else has_openpyxl
    opx = openpyxl if openpyxl_mod is None else openpyxl_mod
    xlrd_backend = xlrd if xlrd_mod is None else xlrd_mod
    cell_limit = MAX_EXCEL_SHEET_CELLS if max_sheet_cells is None else max_sheet_cells
    if not os.path.exists(filepath):

        def missing_file_gen() -> Iterator[dict[str, Any]]:
            logging.error(f"Excel file not found: {filepath}")
            yield from ()

        yield ("", missing_file_gen())
        return

    def unreadable_workbook(exc: Exception) -> Iterator[dict[str, Any]]:
        logging.error(f"File IO Error extracting from Excel {filepath}: {exc}")
        yield from ()

    try:
        file_data = _read_excel_data(filepath)
    except OSError as exc:
        yield ("", unreadable_workbook(exc))
        return

    def legacy_sheets(workbook: Any) -> Iterator[tuple[str, Iterator[dict[str, Any]]]]:
        names = workbook.sheet_names()
        for name in [sheet_name] if sheet_name else names:

            def sheet_generator_xls(name: str = name) -> Iterator[dict[str, Any]]:
                if name not in names:
                    logging.error(f"Sheet '{name}' not found in {filepath}")
                    return
                ws = workbook.sheet_by_name(name)
                effective_cols = ws.ncols
                if ws.nrows * effective_cols > cell_limit:
                    raise ExtractionError(
                        f"Sheet '{name}' exceeds the maximum expanded worksheet size "
                        f"of {cell_limit} cells."
                    )
                raw_rows = [
                    [ws.cell_value(r, c) for c in range(effective_cols)] for r in range(ws.nrows)
                ]
                if raw_rows and effective_cols:
                    for rlow, rhigh, clow, chigh in ws.merged_cells:
                        if rlow >= len(raw_rows) or clow >= effective_cols:
                            continue
                        top_left = raw_rows[rlow][clow]
                        if top_left is not None:
                            for r in range(rlow, min(rhigh, len(raw_rows))):
                                for c in range(clow, min(chigh, effective_cols)):
                                    if raw_rows[r][c] is None or str(raw_rows[r][c]).strip() == "":
                                        raw_rows[r][c] = top_left
                yield from process_sheet_rows(raw_rows, sheet_name=name)

            yield (name, sheet_generator_xls())

    try:
        if check_archive_fn is not None:
            check_archive_fn(file_data)
        else:
            _check_excel_archive(
                file_data,
                max_archive_bytes=max_archive_bytes,
                max_member_bytes=max_member_bytes,
                max_sheet_cells=cell_limit,
                has_defusedxml=has_defusedxml,
                et_mod=et_mod,
            )
    except zipfile.BadZipFile as exc:
        if xlrd_backend is None:
            yield ("", unreadable_workbook(exc))
            return
        try:
            workbook_xls = xlrd_backend.open_workbook(file_contents=file_data)
        except Exception as legacy_error:
            yield ("", unreadable_workbook(legacy_error))
            return
        try:
            yield from legacy_sheets(workbook_xls)
        finally:
            workbook_xls.release_resources()
        return

    if not use_openpyxl or opx is None:
        yield (
            "",
            unreadable_workbook(
                ExtractionError("openpyxl is required to extract modern Excel workbooks.")
            ),
        )
        return

    try:
        wb = opx.load_workbook(io.BytesIO(file_data), data_only=True)
    except Exception as exc:
        yield ("", unreadable_workbook(exc))
        return

    wb_raw: Any = None
    wb_closed = False
    try:
        sheet_names = [sheet_name] if sheet_name else wb.sheetnames

        for sname in sheet_names:

            def sheet_generator(name: str = sname) -> Iterator[dict[str, Any]]:
                nonlocal wb_raw
                if name not in wb.sheetnames:
                    logging.error(f"Sheet '{name}' not found in {filepath}")
                    return
                ws = wb[name]
                max_r = ws.max_row or 0
                max_c = ws.max_column or 0
                if max_r * max_c > cell_limit:
                    # Clipping columns can drop scaling and access fields.
                    raise ExtractionError(
                        f"Sheet '{name}' exceeds the maximum expanded worksheet size "
                        f"of {cell_limit} cells."
                    )
                rows = [list(r) for r in ws.iter_rows(values_only=True)]
                # Recover uncached formulas BEFORE merged_cells propagation so merged
                # formula cells inherit the formula expression rather than None.
                if rows and any(any(c is None for c in r) for r in rows):
                    local_raw: Any = None
                    try:
                        if wb_raw is None and opx is not None:
                            loaded = opx.load_workbook(
                                io.BytesIO(file_data), read_only=True, data_only=False
                            )
                            if wb_closed:
                                local_raw = loaded
                            else:
                                wb_raw = loaded
                        raw_book = local_raw if local_raw is not None else wb_raw
                        ws_raw = raw_book[name]
                        originals = ws_raw.iter_rows(
                            max_row=max_r, max_col=len(rows[0]), values_only=True
                        )
                        for row, original in zip(rows, originals, strict=False):
                            for idx, raw_val in enumerate(original):
                                if (
                                    row[idx] is None
                                    and isinstance(raw_val, str)
                                    and raw_val.startswith("=")
                                ):
                                    row[idx] = raw_val
                    except (OSError, ValueError, KeyError, zipfile.BadZipFile) as exc:
                        raise ExtractionError(
                            f"Excel formula recovery failed on sheet {name!r}."
                        ) from exc
                    finally:
                        if local_raw is not None:
                            local_raw.close()

                if hasattr(ws, "merged_cells") and ws.merged_cells:
                    for rng in list(ws.merged_cells.ranges):
                        if rng.min_row <= len(rows) and rng.min_col <= (
                            len(rows[0]) if rows else 0
                        ):
                            top_left = rows[rng.min_row - 1][rng.min_col - 1]
                            if top_left is not None:
                                max_row_bound = min(rng.max_row, len(rows))
                                for r_idx in range(rng.min_row - 1, max_row_bound):
                                    row_len = len(rows[r_idx])
                                    max_col_bound = min(rng.max_col, row_len)
                                    for c_idx in range(rng.min_col - 1, max_col_bound):
                                        if (
                                            rows[r_idx][c_idx] is None
                                            or str(rows[r_idx][c_idx]).strip() == ""
                                        ):
                                            rows[r_idx][c_idx] = top_left
                yield from process_sheet_rows(rows, sheet_name=name)

            yield (sname, sheet_generator())
    finally:
        wb_closed = True
        if wb_raw is not None:
            wb_raw.close()
        wb.close()


def extract_from_excel(
    filepath: str,
    sheet_name: str | None = None,
    *,
    has_openpyxl: bool | None = None,
    openpyxl_mod: Any = None,
    xlrd_mod: Any = None,
    max_sheet_cells: int | None = None,
    max_archive_bytes: int | None = None,
    max_member_bytes: int | None = None,
    has_defusedxml: bool | None = None,
    et_mod: Any = None,
    check_archive_fn: Callable[[bytes], None] | None = None,
) -> Iterator[Iterator[dict[str, Any]]]:
    """Extract all candidate register tables from an Excel workbook."""
    use_openpyxl = HAS_OPENPYXL if has_openpyxl is None else has_openpyxl
    xlrd_backend = xlrd if xlrd_mod is None else xlrd_mod
    if not filepath.lower().endswith(".xls") and not use_openpyxl:
        logging.error("openpyxl is required for Excel extraction.")
        return iter([])
    if filepath.lower().endswith(".xls") and xlrd_backend is None:
        logging.error("xlrd is required for legacy Excel extraction.")
        return iter([])

    return (
        rows
        for _, rows in iter_excel_sheets(
            filepath,
            sheet_name,
            has_openpyxl=has_openpyxl,
            openpyxl_mod=openpyxl_mod,
            xlrd_mod=xlrd_mod,
            max_sheet_cells=max_sheet_cells,
            max_archive_bytes=max_archive_bytes,
            max_member_bytes=max_member_bytes,
            has_defusedxml=has_defusedxml,
            et_mod=et_mod,
            check_archive_fn=check_archive_fn,
        )
    )
