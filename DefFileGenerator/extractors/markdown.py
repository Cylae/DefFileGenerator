#!/usr/bin/env python3
"""Markdown (.md) GFM pipe-table and grid-table Modbus register extraction."""

from __future__ import annotations

import logging
import os
import re
from collections.abc import Iterator
from typing import Any

from .columns import (
    COLUMN_MAPPING,
    apply_footnotes_to_row,
    extract_footnote_definitions,
    infer_table_columns,
    is_secondary_header_row,
    section_register_type_from_heading,
)
from .security import (
    MAX_EXCEL_SHEET_CELLS,
    MAX_HEADER_COLUMNS,
    ExtractionError,
    _read_document_data,
)

_HEADING_RE = re.compile(r"^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$")
_FENCE_RE = re.compile(r"^\s{0,3}(`{3,}|~{3,})")
_GFM_ALIGN_CELL_RE = re.compile(r"^:?-{1,}:?$")
_GRID_BORDER_RE = re.compile(r"^\s*\+(?:[-=]+\+)+\s*$")
_GRID_HEADER_BORDER_RE = re.compile(r"^\s*\+(?:=+\+)+\s*$")


def _split_pipe_row(line: str) -> list[str]:
    """Split a Markdown pipe-table row into trimmed cells, honoring escaped pipes."""
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|") and not stripped.endswith("\\|"):
        stripped = stripped[:-1]

    cells: list[str] = []
    buf: list[str] = []
    escaped = False
    for ch in stripped:
        if escaped:
            buf.append(ch)
            escaped = False
        elif ch == "\\":
            escaped = True
        elif ch == "|":
            cells.append("".join(buf).strip())
            buf.clear()
        else:
            buf.append(ch)
    if escaped:
        buf.append("\\")
    cells.append("".join(buf).strip())
    return cells


def _is_gfm_separator_line(line: str) -> bool:
    if "|" not in line:
        return False
    cells = _split_pipe_row(line)
    non_empty = [c for c in cells if c != ""]
    if not non_empty:
        return False
    return all(_GFM_ALIGN_CELL_RE.fullmatch(c.replace(" ", "")) for c in non_empty)


def _rows_to_table_dicts(
    headers: list[str],
    data_rows: list[list[str]],
    *,
    section_fc: str | None,
    footnotes: dict[str, str],
) -> list[dict[str, Any]]:
    if not headers or not data_rows:
        return []
    if len(headers) > MAX_HEADER_COLUMNS:
        raise ExtractionError(f"Markdown table exceeds {MAX_HEADER_COLUMNS} column headings.")

    unique_headers: list[str] = []
    counts: dict[str, int] = {}
    for h in headers:
        base = h.strip() or "col"
        counts[base] = counts.get(base, 0) + 1
        unique_headers.append(base if counts[base] == 1 else f"{base}_{counts[base]}")

    reg_aliases = set(COLUMN_MAPPING["RegisterType"])
    active_headers = list(unique_headers)
    out: list[dict[str, Any]] = []
    total_cells = 0

    for row in data_rows:
        total_cells += max(len(row), len(active_headers))
        if total_cells > MAX_EXCEL_SHEET_CELLS:
            raise ExtractionError(
                f"Markdown table exceeds maximum cell limit of {MAX_EXCEL_SHEET_CELLS}."
            )
        if not any(cell.strip() for cell in row):
            continue
        if is_secondary_header_row(row):
            new_headers: list[str] = []
            c_map: dict[str, int] = {}
            for cell in row:
                base = cell.strip() or "col"
                c_map[base] = c_map.get(base, 0) + 1
                new_headers.append(base if c_map[base] == 1 else f"{base}_{c_map[base]}")
            active_headers = new_headers
            continue

        row_dict: dict[str, Any] = {
            active_headers[idx]: (row[idx].strip() if idx < len(row) else "")
            for idx in range(len(active_headers))
        }
        if section_fc:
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
                row_dict["RegisterType"] = section_fc

        if footnotes:
            apply_footnotes_to_row(row_dict, footnotes)
        out.append(row_dict)

    return out


def _parse_grid_table(lines: list[str]) -> tuple[list[str], list[list[str]]]:
    """Parse a reStructuredText/Pandoc-style +---+---+ grid table."""
    if not lines or len(lines) < 3:
        return [], []

    border_line = lines[0].strip()
    col_starts = [idx for idx, ch in enumerate(border_line) if ch == "+"]
    if len(col_starts) < 2:
        return [], []

    col_ranges = list(zip(col_starts[:-1], col_starts[1:], strict=True))
    row_blocks: list[list[str]] = []
    current_cells = [""] * len(col_ranges)
    has_content = False
    header_split_idx: int | None = None

    for line in lines[1:]:
        if _GRID_BORDER_RE.match(line):
            if has_content:
                row_blocks.append([c.strip() for c in current_cells])
                current_cells = [""] * len(col_ranges)
                has_content = False
            if _GRID_HEADER_BORDER_RE.match(line) and header_split_idx is None:
                header_split_idx = len(row_blocks)
            continue

        if "|" in line:
            has_content = True
            for idx, (start, end) in enumerate(col_ranges):
                segment = line[start + 1 : end] if len(line) > start + 1 else ""
                if segment.endswith("|"):
                    segment = segment[:-1]
                piece = segment.strip()
                if piece:
                    current_cells[idx] = f"{current_cells[idx]} {piece}".strip()

    if has_content:
        row_blocks.append([c.strip() for c in current_cells])

    if not row_blocks:
        return [], []

    if header_split_idx is not None and 1 <= header_split_idx < len(row_blocks):
        headers = [
            " ".join(row_blocks[r][c] for r in range(header_split_idx) if row_blocks[r][c]).strip()
            for c in range(len(col_ranges))
        ]
        data_rows = row_blocks[header_split_idx:]
        return headers, data_rows

    inferred = infer_table_columns([list(r) for r in row_blocks[:10]])
    if inferred is not None and len(row_blocks) >= 1:
        # Distinguish headerless numeric tables from headered tables without === separator.
        first_has_header_kw = any(
            any(k in c.casefold() for k in ("address", "addr", "name", "type", "register"))
            for c in row_blocks[0]
        )
        if not first_has_header_kw:
            return inferred, row_blocks

    return row_blocks[0], row_blocks[1:]


def extract_from_markdown(filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
    """Extract bounded register tables from a Markdown (.md) document."""
    if not os.path.exists(filepath):
        logging.error(f"Markdown file not found: {filepath}")
        return iter([])

    def md_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
        try:
            raw_bytes = _read_document_data(filepath)
        except OSError as exc:
            logging.error(f"File IO Error reading Markdown {filepath}: {exc}")
            return

        if b"\x00" in raw_bytes:
            raise ExtractionError("NUL characters are not valid in Markdown input.")
        try:
            text = raw_bytes.decode("utf-8-sig")
        except UnicodeDecodeError as exc:
            raise ExtractionError(f"Markdown UTF-8 decoding failed in {filepath}: {exc}") from exc

        lines = text.splitlines()
        footnotes = extract_footnote_definitions(lines)

        current_fc: str | None = None
        fence_marker: str | None = None
        idx = 0
        total_lines = len(lines)

        while idx < total_lines:
            line = lines[idx]
            fence_match = _FENCE_RE.match(line)
            if fence_match:
                marker_char = fence_match.group(1)[0]
                if fence_marker is None:
                    fence_marker = marker_char
                elif fence_marker == marker_char:
                    fence_marker = None
                idx += 1
                continue
            if fence_marker is not None:
                idx += 1
                continue

            heading_match = _HEADING_RE.match(line)
            if heading_match:
                sec_fc = section_register_type_from_heading(heading_match.group(2))
                if sec_fc:
                    current_fc = sec_fc
                idx += 1
                continue

            # 1. Grid table (+---+...+)
            if _GRID_BORDER_RE.match(line):
                grid_lines = [line]
                idx += 1
                while idx < total_lines and (
                    _GRID_BORDER_RE.match(lines[idx]) or lines[idx].lstrip().startswith("|")
                ):
                    grid_lines.append(lines[idx])
                    idx += 1
                grid_headers, grid_data_rows = _parse_grid_table(grid_lines)
                rows = _rows_to_table_dicts(
                    grid_headers,
                    grid_data_rows,
                    section_fc=current_fc,
                    footnotes=footnotes,
                )
                if rows:

                    def _grid_gen(items: list[dict[str, Any]] = rows) -> Iterator[dict[str, Any]]:
                        yield from items

                    yield _grid_gen()
                continue

            # 2. GFM pipe table (header + |---|---| separator + rows)
            if "|" in line and idx + 1 < total_lines and _is_gfm_separator_line(lines[idx + 1]):
                pipe_headers = _split_pipe_row(line)
                idx += 2
                pipe_data_rows: list[list[str]] = []
                while idx < total_lines:
                    row_line = lines[idx]
                    if not row_line.strip() or "|" not in row_line or _HEADING_RE.match(row_line):
                        break
                    if _is_gfm_separator_line(row_line):
                        idx += 1
                        continue
                    pipe_data_rows.append(_split_pipe_row(row_line))
                    idx += 1

                rows = _rows_to_table_dicts(
                    pipe_headers,
                    pipe_data_rows,
                    section_fc=current_fc,
                    footnotes=footnotes,
                )
                if rows:

                    def _pipe_gen(items: list[dict[str, Any]] = rows) -> Iterator[dict[str, Any]]:
                        yield from items

                    yield _pipe_gen()
                continue

            idx += 1

    return md_tables_generator()
