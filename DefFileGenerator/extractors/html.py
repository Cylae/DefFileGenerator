#!/usr/bin/env python3
"""HTML (.html, .htm) safe register table extraction with colspan/rowspan and FC propagation."""

from __future__ import annotations

import logging
import os
import re
from collections.abc import Iterator
from html.parser import HTMLParser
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
    MAX_EXCEL_SHEET_CELLS,
    MAX_HEADER_COLUMNS,
    ExtractionError,
    _read_document_data,
)

_MAX_COLSPAN = 64
_MAX_ROWSPAN = 256
_HEADING_TAGS = frozenset({"h1", "h2", "h3", "h4", "h5", "h6"})
_VOID_TAGS = frozenset(
    {
        "area",
        "base",
        "br",
        "col",
        "embed",
        "hr",
        "img",
        "input",
        "link",
        "meta",
        "param",
        "source",
        "track",
        "wbr",
    }
)
_BLOCK_TEXT_TAGS = frozenset({"p", "li", "small", "footer", "figcaption"})


def _parse_span(raw_val: str | None, *, max_allowed: int, kind: str) -> int:
    if not raw_val:
        return 1
    try:
        val = int(raw_val.strip())
    except ValueError:
        return 1
    if val <= 0:
        return 1
    if val > max_allowed:
        raise ExtractionError(
            f"HTML cell {kind}={val} exceeds maximum allowed span of {max_allowed}."
        )
    return val


class _TableDOMParser(HTMLParser):
    """Safe stdlib HTMLParser extracting headings, captions, tables, and note blocks."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.events: list[tuple[str, Any]] = []
        self.note_lines: list[str] = []

        self._ignore_depth = 0
        self._heading_buf: list[str] | None = None
        self._note_buf: list[str] | None = None

        # Stack of isolated per-table frames so nested <table> never clobbers outer rows/cells.
        self._table_stack: list[dict[str, Any]] = []

    def _flush_caption(self, tbl: dict[str, Any]) -> None:
        if tbl["caption_buf"] is not None:
            tbl["caption"] = " ".join("".join(tbl["caption_buf"]).split())
            tbl["caption_buf"] = None

    def _flush_current_cell(self, tbl: dict[str, Any]) -> None:
        cell = tbl["current_cell"]
        if cell is None:
            return
        text = re.sub(r"\s+", " ", "".join(cell["parts"])).strip()
        cell["text"] = text
        if cell["is_tfoot"] and text:
            tbl["tfoot_lines"].append(text)
            self.note_lines.append(text)
        if tbl["current_row"] is not None and not cell["is_tfoot"]:
            tbl["current_row"].append(cell)
        tbl["current_cell"] = None

    def _flush_current_row(self, tbl: dict[str, Any]) -> None:
        self._flush_caption(tbl)
        self._flush_current_cell(tbl)
        if tbl["current_row"] is not None:
            if tbl["current_row"]:
                if tbl["in_thead"]:
                    tbl["thead_rows"] += 1
                tbl["rows"].append(tbl["current_row"])
            tbl["current_row"] = None

    def _pop_table_frame(self) -> None:
        if not self._table_stack:
            return
        self._flush_current_row(self._table_stack[-1])
        completed = self._table_stack.pop()
        if not self._table_stack:
            self.events.append(("table", completed))
            return
        parent_tbl = self._table_stack[-1]
        if len(completed["rows"]) >= 2:
            self.events.append(("table", completed))
        elif parent_tbl["current_cell"] is not None:
            nested_txt = " ".join(
                str(c.get("text") or "").strip()
                for r in completed["rows"]
                for c in r
                if str(c.get("text") or "").strip()
            )
            if nested_txt:
                parent_tbl["current_cell"]["parts"].append(f" {nested_txt} ")

    def close(self) -> None:
        super().close()
        if self._heading_buf is not None:
            heading_txt = " ".join("".join(self._heading_buf).split())
            if heading_txt:
                self.events.append(("heading", heading_txt))
            self._heading_buf = None
        if self._note_buf is not None:
            txt = "".join(self._note_buf)
            for line in txt.splitlines():
                s = line.strip()
                if s:
                    self.note_lines.append(s)
            self._note_buf = None
        while self._table_stack:
            self._pop_table_frame()

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tag_low = tag.lower()
        if tag_low in {"script", "style", "noscript"}:
            self._ignore_depth += 1
            return
        if self._ignore_depth > 0:
            return

        attr_map = {k.lower(): (v or "") for k, v in attrs}

        if tag_low in _HEADING_TAGS and not self._table_stack:
            self._heading_buf = []
            return

        if tag_low == "table":
            if self._table_stack and self._table_stack[-1]["current_cell"] is None:
                self._pop_table_frame()
            self._table_stack.append(
                {
                    "caption": "",
                    "caption_buf": None,
                    "rows": [],
                    "tfoot_lines": [],
                    "in_tfoot": False,
                    "in_thead": False,
                    "thead_rows": 0,
                    "current_row": None,
                    "current_cell": None,
                }
            )
            return

        if not self._table_stack:
            if tag_low in _BLOCK_TEXT_TAGS:
                self._note_buf = []
            elif tag_low == "br" and self._note_buf is not None:
                self._note_buf.append("\n")
            return

        top_tbl = self._table_stack[-1]
        if tag_low == "caption":
            self._flush_current_row(top_tbl)
            top_tbl["caption_buf"] = []
        elif tag_low == "thead":
            self._flush_current_row(top_tbl)
            top_tbl["in_thead"] = True
            top_tbl["in_tfoot"] = False
        elif tag_low == "tbody":
            self._flush_current_row(top_tbl)
            top_tbl["in_thead"] = False
            top_tbl["in_tfoot"] = False
        elif tag_low == "tfoot":
            self._flush_current_row(top_tbl)
            top_tbl["in_tfoot"] = True
            top_tbl["in_thead"] = False
        elif tag_low == "tr":
            self._flush_current_row(top_tbl)
            top_tbl["current_row"] = []
        elif tag_low in {"th", "td"}:
            self._flush_caption(top_tbl)
            self._flush_current_cell(top_tbl)
            if top_tbl["current_row"] is None:
                top_tbl["current_row"] = []
            top_tbl["current_cell"] = {
                "tag": tag_low,
                "is_thead": bool(top_tbl["in_thead"] or tag_low == "th"),
                "is_tfoot": bool(top_tbl["in_tfoot"]),
                "colspan": _parse_span(
                    attr_map.get("colspan"), max_allowed=_MAX_COLSPAN, kind="colspan"
                ),
                "rowspan": _parse_span(
                    attr_map.get("rowspan"), max_allowed=_MAX_ROWSPAN, kind="rowspan"
                ),
                "parts": [],
            }
        elif tag_low == "br" and top_tbl["current_cell"] is not None:
            top_tbl["current_cell"]["parts"].append(" ")
        elif tag_low == "sup" and top_tbl["current_cell"] is not None:
            top_tbl["current_cell"]["parts"].append("[")

    def handle_endtag(self, tag: str) -> None:
        tag_low = tag.lower()
        if tag_low in {"script", "style", "noscript"}:
            if self._ignore_depth > 0:
                self._ignore_depth -= 1
            return
        if self._ignore_depth > 0:
            return

        if tag_low in _HEADING_TAGS and self._heading_buf is not None:
            heading_txt = " ".join("".join(self._heading_buf).split())
            if heading_txt:
                self.events.append(("heading", heading_txt))
            self._heading_buf = None
            return

        if not self._table_stack:
            if tag_low in _BLOCK_TEXT_TAGS and self._note_buf is not None:
                txt = "".join(self._note_buf)
                for line in txt.splitlines():
                    s = line.strip()
                    if s:
                        self.note_lines.append(s)
                self._note_buf = None
            return

        top_tbl = self._table_stack[-1]
        if tag_low == "sup" and top_tbl["current_cell"] is not None:
            top_tbl["current_cell"]["parts"].append("]")
        elif tag_low == "caption" and top_tbl["caption_buf"] is not None:
            self._flush_caption(top_tbl)
        elif tag_low == "thead":
            self._flush_current_row(top_tbl)
            top_tbl["in_thead"] = False
        elif tag_low == "tbody":
            self._flush_current_row(top_tbl)
        elif tag_low == "tfoot":
            self._flush_current_row(top_tbl)
            top_tbl["in_tfoot"] = False
        elif tag_low in {"th", "td"}:
            self._flush_current_cell(top_tbl)
        elif tag_low == "tr":
            self._flush_current_row(top_tbl)
        elif tag_low == "table":
            self._pop_table_frame()

    def handle_data(self, data: str) -> None:
        if self._ignore_depth > 0:
            return
        if self._heading_buf is not None:
            self._heading_buf.append(data)
            return
        if self._table_stack:
            top_tbl = self._table_stack[-1]
            if top_tbl["caption_buf"] is not None:
                top_tbl["caption_buf"].append(data)
            elif top_tbl["current_cell"] is not None:
                top_tbl["current_cell"]["parts"].append(data)
            return
        if self._note_buf is not None:
            self._note_buf.append(data)


def _expand_html_grid(raw_rows: list[list[dict[str, Any]]]) -> list[list[str]]:
    """Expand rowspan and colspan cells into a uniform 2D string grid."""
    grid: list[list[str | None]] = []
    total_cells = 0
    max_cols_seen = 0

    for r_idx, row_cells in enumerate(raw_rows):
        while len(grid) <= r_idx:
            grid.append([])
        if len(grid) * max_cols_seen > MAX_EXCEL_SHEET_CELLS:
            raise ExtractionError(
                f"HTML table exceeds maximum cell limit of {MAX_EXCEL_SHEET_CELLS}."
            )
        c_idx = 0
        for cell in row_cells:
            while c_idx < len(grid[r_idx]) and grid[r_idx][c_idx] is not None:
                c_idx += 1

            colspan = int(cell["colspan"])
            rowspan = int(cell["rowspan"])
            text = str(cell["text"])

            if c_idx + colspan > MAX_HEADER_COLUMNS:
                raise ExtractionError(f"HTML table exceeds {MAX_HEADER_COLUMNS} columns.")
            if c_idx + colspan > max_cols_seen:
                max_cols_seen = c_idx + colspan
            if (r_idx + rowspan) * max_cols_seen > MAX_EXCEL_SHEET_CELLS:
                raise ExtractionError(
                    f"HTML table exceeds maximum cell limit of {MAX_EXCEL_SHEET_CELLS}."
                )

            for dr in range(rowspan):
                target_r = r_idx + dr
                while len(grid) <= target_r:
                    grid.append([])
                row_buf = grid[target_r]
                while len(row_buf) < c_idx + colspan:
                    row_buf.append(None)
                for dc in range(colspan):
                    if row_buf[c_idx + dc] is None:
                        row_buf[c_idx + dc] = text
                        total_cells += 1
                        if total_cells > MAX_EXCEL_SHEET_CELLS:
                            raise ExtractionError(
                                f"HTML table exceeds maximum cell limit of {MAX_EXCEL_SHEET_CELLS}."
                            )
            c_idx += colspan

    max_cols = max((len(r) for r in grid), default=0)
    if max_cols == 0:
        return []
    if len(grid) * max_cols > MAX_EXCEL_SHEET_CELLS:
        raise ExtractionError(f"HTML table exceeds maximum cell limit of {MAX_EXCEL_SHEET_CELLS}.")
    return [
        [str(row[c]) if c < len(row) and row[c] is not None else "" for c in range(max_cols)]
        for row in grid
    ]


def _extract_table_rows(
    table_info: dict[str, Any],
    *,
    section_fc: str | None,
    footnotes: dict[str, str],
) -> list[dict[str, Any]]:
    grid = _expand_html_grid(table_info["rows"])
    if not grid:
        return []

    caption = str(table_info.get("caption") or "").strip()
    active_fc = section_register_type_from_heading(caption) or section_fc

    # Detect best header row within first 6 rows.
    best_idx = 0
    best_score = 0
    for idx, r in enumerate(grid[:6]):
        score = sum(1 for c in r if c and any(k in c.casefold() for k in MODBUS_HEADER_KEYWORDS))
        if score > best_score:
            best_score = score
            best_idx = idx

    if best_score >= 2:
        headers = list(grid[best_idx])
        if best_idx > 0:
            prev = grid[best_idx - 1]
            for c_i in range(len(headers)):
                if not headers[c_i] and c_i < len(prev) and prev[c_i]:
                    headers[c_i] = prev[c_i]
        data_rows = grid[best_idx + 1 :]
        for pre_r in grid[:best_idx]:
            pre_text = " ".join(c for c in pre_r if c)
            pre_fc = section_register_type_from_heading(pre_text)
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
        # Detect full-width colspan FC banner inside table body.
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


def extract_from_html(filepath: str) -> Iterator[Iterator[dict[str, Any]]]:
    """Extract bounded register tables from an HTML (.html / .htm) document."""
    if not os.path.exists(filepath):
        logging.error(f"HTML file not found: {filepath}")
        return iter([])

    def html_tables_generator() -> Iterator[Iterator[dict[str, Any]]]:
        try:
            raw_bytes = _read_document_data(filepath)
        except OSError as exc:
            logging.error(f"File IO Error reading HTML {filepath}: {exc}")
            return

        if b"\x00" in raw_bytes:
            raise ExtractionError("NUL characters are not valid in HTML input.")

        try:
            text = raw_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            try:
                text = raw_bytes.decode("cp1252")
            except UnicodeDecodeError as exc:
                raise ExtractionError(f"HTML decoding failed in {filepath}: {exc}") from exc

        parser = _TableDOMParser()
        parser.feed(text)
        parser.close()

        footnotes = extract_footnote_definitions(parser.note_lines)
        current_fc: str | None = None

        for kind, payload in parser.events:
            if kind == "heading":
                sec_fc = section_register_type_from_heading(str(payload))
                if sec_fc:
                    current_fc = sec_fc
            elif kind == "table":
                rows = _extract_table_rows(
                    payload,
                    section_fc=current_fc,
                    footnotes=footnotes,
                )
                if rows:

                    def _tbl_gen(items: list[dict[str, Any]] = rows) -> Iterator[dict[str, Any]]:
                        yield from items

                    yield _tbl_gen()

    return html_tables_generator()
