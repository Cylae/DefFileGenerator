#!/usr/bin/env python3
"""Read-only batch generator producing WebdynSunPM (.csv) and WebdynSun (.ini) definitions.

Traverses a local or SMB manufacturer documentation dataset (such as
``\\\\WDN-FILES.WEBDYN.COM\\Support\\Equipementiers``) in strict read-only mode, extracts
register tables across all supported formats (existing Webdyn CSV, raw CSV/TSV, XLSX/XLSM/XLS,
XML, JSON, HTML/HTM, and PDF with bounded subprocess timeouts), validates every output against
all 5 Apollo-Standard WebdynSunPM pillars, and compiles a 1:1 companion WebdynSun ``.ini`` file.

Local outputs are organized under ``<output>/WebdynSunPM/<Manufacturer>/<Range>/`` and
``<output>/WebdynSun/<Manufacturer>/<Range>/`` along with ``GENERATION_REPORT.md`` and
``generation_manifest.json``.
"""

from __future__ import annotations

import argparse
import csv
import ctypes
import hashlib
import io
import json
import logging
import os
import re
import shutil
import stat
import subprocess
import sys
import tempfile
import time
from collections import defaultdict
from collections.abc import Iterator
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import asdict, dataclass
from datetime import UTC, datetime
from html.parser import HTMLParser
from pathlib import Path, PureWindowsPath
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from DefFileGenerator.def_gen import Generator, GeneratorConfig, peek_generator, run_generator  # noqa: E402
from DefFileGenerator.extractor import Extractor  # noqa: E402
from DefFileGenerator.io_utils import staged_text_output  # noqa: E402
from DefFileGenerator.knowledge_miner import auto_fix_definition_file  # noqa: E402
from DefFileGenerator.main import infer_metadata_from_filename  # noqa: E402
from DefFileGenerator.production_governor import verify_file_pillars  # noqa: E402
from DefFileGenerator.webdynsun_ini import (  # noqa: E402
    convert_sunpm_csv_to_webdynsun_ini,
    verify_webdynsun_ini,
)

DEFAULT_SHARE_PATH = r"\\WDN-FILES.WEBDYN.COM\Support\Equipementiers"
DEFAULT_OUTPUT_DIR = REPO_ROOT / "generated_definitions"

SUPPORTED_EXTENSIONS = frozenset(
    {".pdf", ".xlsx", ".xlsm", ".xltx", ".xltm", ".xls", ".csv", ".xml", ".json", ".html", ".htm"}
)

NOISE_DIRS = frozenset(
    {
        ".git",
        "__pycache__",
        "logs",
        "log",
        "captures",
        "capture",
        "traces",
        "dumps",
        "firmware",
        "software",
        "drivers",
        "backup",
        "backups",
        "old",
        "archive",
        "archives",
        "data",
        "telemetry",
        "scripts",
        "images",
        "photos",
        "videos",
        "installation_files",
    }
)

MODBUS_PDF_RE = re.compile(
    r"(modbus|register|registre|protocol|protocole|table|mapping|sunspec|pics|jbus|addr|memory|rtu|tcp|definition)",
    re.IGNORECASE,
)

CATEGORY_TO_PREFIX = {
    "Inverter": "INV",
    "Meter": "MET",
    "Sensor": "SEN",
    "Battery": "BAT",
    "BESS": "BAT",
    "Storage": "BAT",
    "Communication": "COM",
    "Logger": "COM",
    "Gateway": "COM",
}

FORBIDDEN_MODEL_SUFFIXES = ("_2", "_test", "_draft", "_wip", "_old", "_copy")
FORBIDDEN_MODEL_EXACT = frozenset({"2", "test", "draft", "wip", "old", "copy"})
_LINE_BREAK_RE = re.compile(r"[\r\n\x0b\x0c\x1c-\x1e\x85\u2028\u2029]+")
_ADDR_HYPHEN_LEN_RE = re.compile(r"^(\d+)-(\d+)$")
_ADDR_U8_LOW_RE = re.compile(r"^(\d+)_0_8$")
_ADDR_U8_HIGH_RE = re.compile(r"^(\d+)_8_8$")
_ADDR_TRAILING_NUM_RE = re.compile(r"^(\d+)_\d+$")
_SHARED_GENERATOR = Generator()


@dataclass(frozen=True)
class SourceCandidate:
    """Metadata describing a discovered source file under the input root."""

    rel_path: str
    abs_path: str
    ext: str
    size_bytes: int
    vendor_folder: str


@dataclass
class GenerationEntry:
    """Outcome record for a single inspected source file."""

    source_rel_path: str
    vendor: str
    ext: str
    size_bytes: int
    source_sha256: str
    status: str
    detail: str
    register_count: int = 0
    sunpm_csv: str = ""
    webdynsun_ini: str = ""


class _HTMLTableParser(HTMLParser):
    """Minimal dependency-free HTML <table> extractor."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.tables: list[list[list[str]]] = []
        self._table_depth = 0
        self._current_table: list[list[str]] = []
        self._current_row: list[str] | None = None
        self._cell_parts: list[str] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        if t == "table":
            if self._table_depth == 0:
                self._current_table = []
            self._table_depth += 1
        elif t == "tr" and self._table_depth == 1:
            self._current_row = []
        elif t in {"th", "td"} and self._table_depth == 1 and self._current_row is not None:
            self._cell_parts = []

    def handle_data(self, data: str) -> None:
        if self._cell_parts is not None:
            self._cell_parts.append(data)

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in {"th", "td"} and self._cell_parts is not None and self._current_row is not None:
            text = " ".join("".join(self._cell_parts).split())
            self._current_row.append(text)
            self._cell_parts = None
        elif t == "tr" and self._table_depth == 1 and self._current_row is not None:
            if any(cell for cell in self._current_row):
                self._current_table.append(self._current_row)
            self._current_row = None
        elif t == "table" and self._table_depth > 0:
            self._table_depth -= 1
            if self._table_depth == 0 and len(self._current_table) >= 2:
                self.tables.append(self._current_table)
                self._current_table = []


def _to_long_read_path(path_str: str) -> str:
    """Return a long-path-safe Windows path string for read-only traversal when needed."""
    if os.name == "nt" and not path_str.startswith("\\\\?\\"):
        if path_str.startswith("\\\\"):
            return "\\\\?\\UNC\\" + path_str.lstrip("\\")
        if len(path_str) >= 240:
            return "\\\\?\\" + path_str
    return path_str


def _nonlocal_volume(path: Path) -> str | None:
    windows_path = str(path).replace("/", "\\")
    drive = PureWindowsPath(windows_path.removeprefix("\\\\?\\")).drive
    if windows_path.startswith("\\\\") and not re.fullmatch(r"[a-zA-Z]:", drive):
        return "network or device path"
    if sys.platform == "win32" and drive:
        drive_remote = 4  # Windows GetDriveTypeW result for mapped network drives.
        if ctypes.windll.kernel32.GetDriveTypeW(drive + "\\") == drive_remote:
            return "mapped network drive"
    return None


def _require_local_volume(path: Path) -> None:
    if kind := _nonlocal_volume(path):
        raise ValueError(
            f"The equipment share is strictly read-only. Choose a local output path. "
            f"Refusing {kind} {path}."
        )


def ensure_local_output_path(output_path: Path) -> Path:
    """Require a local destination with no symbolic link or reparse component."""
    _require_local_volume(output_path)
    absolute_path = output_path.absolute()
    _require_local_volume(absolute_path)
    for path in reversed((absolute_path, *absolute_path.parents)):
        try:
            metadata = path.lstat()
        except FileNotFoundError:
            continue
        if stat.S_ISLNK(metadata.st_mode) or (
            getattr(metadata, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
        ):
            raise ValueError(f"Refusing symbolic link or reparse point in output path {path}.")
    resolved = absolute_path.resolve()
    _require_local_volume(resolved)
    return resolved


def _ensure_safe_output_path(source_root: Path, output_root: Path) -> Path:
    """Abort if output_root could mutate source_root or repository root itself."""
    src_res = Path(os.path.abspath(str(source_root)))
    out_res = ensure_local_output_path(output_root)
    if _nonlocal_volume(src_res) is None:
        src_res = src_res.resolve()
    if out_res == REPO_ROOT.resolve():
        raise ValueError("Refusing to use repository root directly as output directory.")
    if out_res == src_res or out_res.is_relative_to(src_res) or src_res.is_relative_to(out_res):
        raise ValueError(
            f"Refusing overlapping source ({src_res}) and output ({out_res}) directories; "
            "source share must stay strictly read-only."
        )
    return out_res


def _slug_vendor(raw: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9-]+", "", raw.strip().replace("&", "And").replace("_", "-"))
    cleaned = cleaned.strip("-")
    return cleaned or "GenericVendor"


def _slug_model(raw: str) -> str:
    cleaned = raw.strip().replace("&", "And").replace(" ", "_")
    cleaned = re.sub(r"[^A-Za-z0-9.\-_]+", "_", cleaned)
    cleaned = re.sub(r"_+", "_", cleaned).strip("_.-")
    if not cleaned:
        cleaned = "Model"
    lowered = cleaned.lower()
    if lowered in FORBIDDEN_MODEL_EXACT:
        cleaned = f"{cleaned}_Def"
    else:
        for suffix in FORBIDDEN_MODEL_SUFFIXES:
            if lowered.endswith(suffix):
                cleaned = f"{cleaned}_Def"
                break
    if cleaned.startswith("_") or cleaned.endswith("_"):
        cleaned = cleaned.strip("_") or "Model"
    return cleaned


def _prefix_for_category(category: str) -> str:
    return CATEGORY_TO_PREFIX.get(category.strip(), "OTH")


def _extract_html_tables(local_path: Path) -> Iterator[Iterator[dict[str, Any]]]:
    raw_bytes = local_path.read_bytes()
    text = ""
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if not text:
        text = raw_bytes.decode("utf-8", errors="replace")

    parser = _HTMLTableParser()
    parser.feed(text)
    parser.close()

    for table in parser.tables:
        header = table[0]
        width = len(header)
        if width < 2:
            continue
        col_names = [col or f"col_{idx}" for idx, col in enumerate(header)]
        row_dicts: list[dict[str, Any]] = []
        for row in table[1:]:
            if len(row) < 2:
                continue
            padded = row + [""] * max(0, width - len(row))
            row_dicts.append({col_names[i]: padded[i] for i in range(width)})
        if row_dicts:
            yield iter(row_dicts)


def _silence_noisy_loggers() -> None:
    """Suppress high-volume INFO/WARNING extractor and validator logs during batch runs."""
    logging.getLogger().setLevel(logging.ERROR)
    for name in ("DefFileGenerator", "pdfminer", "openpyxl", "PIL"):
        logging.getLogger(name).setLevel(logging.ERROR)


def _run_pdf_worker(pdf_path: Path, out_json: Path) -> int:
    """Extract and clean register dicts from a single PDF in an isolated subprocess."""
    out_json = _ensure_safe_output_path(pdf_path, out_json)
    _silence_noisy_loggers()
    extractor = Extractor()
    raw_tables = extractor.extract_from_pdf(str(pdf_path))
    has_raw, peeked_raw = peek_generator(raw_tables)
    if not has_raw:
        out_json.write_text("[]", encoding="utf-8")
        return 0
    mapped = list(extractor.map_and_clean(peeked_raw, address_offset=0))
    out_json.write_text(json.dumps(mapped, ensure_ascii=False), encoding="utf-8")
    return 0


def _extract_mapped_rows_for_file(
    candidate: SourceCandidate,
    local_copy: Path,
    pdf_timeout: int,
    tmp_dir: Path,
) -> tuple[str, list[dict[str, Any]], str]:
    """Return ('webdyn_csv' | 'mapped' | 'empty' | 'error' | 'timeout', rows, note)."""
    ext = candidate.ext
    if ext == ".csv":
        raw_bytes = local_copy.read_bytes()
        decoded = ""
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                decoded = raw_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if not decoded:
            decoded = raw_bytes.decode("utf-8", errors="replace")
        first_line = ""
        for ln in decoded.splitlines():
            if ln.strip():
                first_line = ln.strip()
                break
        first_tok = first_line.split(";", 1)[0].strip().lower()
        if first_tok in {"modbus", "modbusrtu", "modbustcp", "modbus_rtu", "modbus_tcp"}:
            return "webdyn_csv", [], decoded

    if ext == ".pdf":
        out_json = tmp_dir / "pdf_mapped.json"
        cmd = [
            sys.executable,
            str(Path(__file__).resolve()),
            "--_pdf-worker",
            str(local_copy),
            str(out_json),
        ]
        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=max(5, pdf_timeout),
                check=False,
            )
        except subprocess.TimeoutExpired:
            return "timeout", [], f"PDF extraction timed out after {pdf_timeout}s"
        if proc.returncode != 0 or not out_json.is_file():
            err = (proc.stderr or proc.stdout or "PDF worker error").strip()
            return "error", [], err[:240]
        try:
            rows = json.loads(out_json.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            return "error", [], str(exc)[:240]
        if not isinstance(rows, list) or not rows:
            return "empty", [], "No register rows extracted from PDF"
        return "mapped", rows, ""

    extractor = Extractor()
    try:
        if ext in {".xlsx", ".xlsm", ".xltx", ".xltm", ".xls"}:
            raw_tables = extractor.extract_from_excel(str(local_copy))
        elif ext == ".csv":
            raw_tables = extractor.extract_from_csv(str(local_copy))
        elif ext == ".xml":
            raw_tables = extractor.extract_from_xml(str(local_copy))
        elif ext == ".json":
            raw_tables = extractor.extract_from_json(str(local_copy))
        elif ext in {".html", ".htm"}:
            raw_tables = _extract_html_tables(local_copy)
        else:
            return "empty", [], f"Unsupported extension {ext}"

        has_raw, peeked_raw = peek_generator(raw_tables)
        if not has_raw:
            return "empty", [], f"No structured tables found in {ext}"
        rows = list(extractor.map_and_clean(peeked_raw, address_offset=0))
        if not rows:
            return "empty", [], f"Tables in {ext} yielded 0 Modbus registers"
        return "mapped", rows, ""
    except Exception as exc:  # pragma: no cover - defensive format quarantine
        return "error", [], f"{type(exc).__name__}: {exc}"[:240]


def _normalize_existing_webdyn_csv(
    decoded_text: str,
    fallback_mfg: str,
    fallback_model: str,
    fallback_cat: str,
    out_csv: Path,
) -> tuple[bool, str, str, str]:
    """Repair an existing Webdyn CSV to canonical 11-col Modbus format and infer metadata."""
    reader = csv.reader(io.StringIO(decoded_text), delimiter=";")
    raw_rows = [r for r in reader if r and any(cell.strip() for cell in r)]
    if len(raw_rows) < 2:
        return False, fallback_mfg, fallback_model, fallback_cat

    hdr = [_LINE_BREAK_RE.sub(" ", c).strip() for c in raw_rows[0][:11]]
    while len(hdr) < 11:
        hdr.append("")
    hdr[0] = "Modbus"
    if not hdr[1]:
        hdr[1] = fallback_cat
    if not hdr[2]:
        hdr[2] = fallback_mfg
    if not hdr[3]:
        hdr[3] = fallback_model

    cat = (
        hdr[1]
        if hdr[1] in CATEGORY_TO_PREFIX or hdr[1] in {"Io", "Display", "Other"}
        else fallback_cat
    )
    mfg = fallback_mfg
    model = hdr[3] or fallback_model

    cleaned_rows: list[list[str]] = [hdr]
    seq_idx = 0
    for row in raw_rows[1:]:
        cells = [_LINE_BREAK_RE.sub(" ", c).strip().replace(";", ",") for c in row[:11]]
        while len(cells) < 11:
            cells.append("")
        fc = cells[1] if cells[1] in {"1", "2", "3", "4"} else "3"
        addr = cells[2]
        if not addr or addr.lower() in {"info2", "address", "addr", "register"}:
            continue
        dtype = cells[3].upper() if cells[3] else "U16"
        if dtype == "STR":
            dtype = "STRING"
        if not _SHARED_GENERATOR.validate_type(dtype):
            dtype = "U16"

        if dtype == "STRING":
            addr = _ADDR_HYPHEN_LEN_RE.sub(r"\1_\2", addr)
            if addr.isdigit():
                addr = f"{addr}_16"
        elif dtype in {"U8", "I8"}:
            addr = _ADDR_U8_LOW_RE.sub(r"\1_0", addr)
            addr = _ADDR_U8_HIGH_RE.sub(r"\1_1", addr)
        elif dtype not in {"BITS", "BIT", "RAW"}:
            addr = _ADDR_TRAILING_NUM_RE.sub(r"\1", addr)
        try:
            ca_val = float(cells[7] or "1")
            ca = f"{ca_val:.6f}"
        except ValueError:
            ca = "1.000000"
        try:
            cb_val = float(cells[8] or "0")
            cb = f"{cb_val:.6f}"
        except ValueError:
            cb = "0.000000"
        action = cells[10] if cells[10] in {str(i) for i in range(13)} else "4"
        name = cells[5] or f"Register_{addr}"
        seq_idx += 1
        cleaned_rows.append(
            [str(seq_idx), fc, addr, dtype, cells[4], name, cells[6], ca, cb, cells[9], action]
        )

    if len(cleaned_rows) < 2:
        return False, mfg, model, cat

    with staged_text_output(str(out_csv), encoding="utf-8") as fp:
        writer = csv.writer(fp, delimiter=";", lineterminator="\r\n")
        writer.writerows(cleaned_rows)

    auto_fix_definition_file(
        out_csv, out_csv, auto_tag=True, normalize_legacy=True, deduplicate=True
    )
    return True, mfg, model, cat


def _force_strict_utf8_crlf(csv_path: Path) -> str:
    """Normalize CSV file bytes to UTF-8 without BOM and strict CRLF, returning decoded text."""
    raw = csv_path.read_bytes()
    if raw.startswith(b"\xef\xbb\xbf"):
        raw = raw[3:]
    text = raw.decode("utf-8", errors="replace").replace("\r\n", "\n").replace("\r", "\n")
    lines = [ln for ln in text.split("\n") if ln]
    normalized = "\r\n".join(lines) + "\r\n"
    with staged_text_output(str(csv_path), encoding="utf-8") as fp:
        fp.write(normalized)
    return normalized


def scan_source_tree(
    source_root: Path,
    *,
    max_pdf_mb: float = 25.0,
    all_pdfs: bool = False,
    scan_workers: int = 8,
) -> tuple[list[SourceCandidate], dict[str, int]]:
    """Walk ``source_root`` strictly read-only, skipping noise folders and oversized binaries."""
    root_str = str(source_root)
    if not os.path.isdir(_to_long_read_path(root_str)):
        raise FileNotFoundError(f"Source directory not found or unreachable: {source_root}")

    stats: dict[str, int] = defaultdict(int)
    candidates: list[SourceCandidate] = []
    max_pdf_bytes = int(max_pdf_mb * 1024 * 1024)

    def _scan_dir(dir_abs: str, rel_parts: tuple[str, ...]) -> list[tuple[str, tuple[str, ...]]]:
        subdirs: list[tuple[str, tuple[str, ...]]] = []
        try:
            with os.scandir(_to_long_read_path(dir_abs)) as it:
                for entry in it:
                    name = entry.name
                    if name.startswith(".") or name.startswith("~$"):
                        stats["skipped_hidden_or_lock"] += 1
                        continue
                    try:
                        if entry.is_dir(follow_symlinks=False):
                            if name.lower() in NOISE_DIRS:
                                stats["skipped_noise_dir"] += 1
                                continue
                            subdirs.append((os.path.join(dir_abs, name), (*rel_parts, name)))
                        elif entry.is_file(follow_symlinks=False):
                            stats["total_files_seen"] += 1
                            ext = Path(name).suffix.lower()
                            if ext not in SUPPORTED_EXTENSIONS:
                                stats["skipped_unsupported_ext"] += 1
                                continue
                            st = entry.stat(follow_symlinks=False)
                            size = int(st.st_size)
                            if size <= 0:
                                stats["skipped_empty_file"] += 1
                                continue
                            if ext == ".pdf":
                                if size > max_pdf_bytes:
                                    stats["skipped_oversized_pdf"] += 1
                                    continue
                                rel_joined = "/".join((*rel_parts, name))
                                if not all_pdfs and not MODBUS_PDF_RE.search(rel_joined):
                                    stats["skipped_non_modbus_pdf"] += 1
                                    continue
                            vendor = rel_parts[0] if rel_parts else "General"
                            candidates.append(
                                SourceCandidate(
                                    rel_path="/".join((*rel_parts, name)),
                                    abs_path=os.path.join(dir_abs, name),
                                    ext=ext,
                                    size_bytes=size,
                                    vendor_folder=vendor,
                                )
                            )
                    except OSError:
                        stats["stat_errors"] += 1
        except OSError:
            stats["scandir_errors"] += 1
        return subdirs

    frontier: list[tuple[str, tuple[str, ...]]] = [(root_str, ())]
    with ThreadPoolExecutor(max_workers=max(1, scan_workers)) as pool:
        while frontier:
            futures = [pool.submit(_scan_dir, d_abs, r_parts) for d_abs, r_parts in frontier]
            next_frontier: list[tuple[str, tuple[str, ...]]] = []
            for fut in as_completed(futures):
                next_frontier.extend(fut.result())
            frontier = next_frontier

    candidates.sort(key=lambda c: (c.ext == ".pdf", c.rel_path.lower()))
    return candidates, dict(stats)


def _process_single_candidate(
    candidate: SourceCandidate,
    pdf_timeout: int,
    work_root: Path,
) -> tuple[SourceCandidate, str, str, bytes | None, str, str, str, str]:
    """Read source file bytes safely into local temp dir and generate verified WebdynSunPM bytes.

    Returns:
        (candidate, status, sha256, csv_bytes, mfg_slug, model_slug, category, detail)
    """
    src_long = _to_long_read_path(candidate.abs_path)
    try:
        with open(src_long, "rb") as fp:
            raw_bytes = fp.read()
    except OSError as exc:
        return candidate, "read_error", "", None, "", "", "", str(exc)[:240]

    src_sha256 = hashlib.sha256(raw_bytes).hexdigest()
    inferred_mfg, inferred_model, inferred_cat = infer_metadata_from_filename(candidate.rel_path)
    vendor_name = candidate.vendor_folder if candidate.vendor_folder != "General" else inferred_mfg
    if inferred_mfg != "Manufacturer" and candidate.vendor_folder.lower() in {"generic", "general"}:
        vendor_name = inferred_mfg

    with tempfile.TemporaryDirectory(prefix="dfg_wdn_", dir=work_root) as work_str:
        work_dir = Path(work_str)
        local_src = work_dir / f"source{candidate.ext}"
        local_src.write_bytes(raw_bytes)

        kind, rows, note = _extract_mapped_rows_for_file(
            candidate, local_src, pdf_timeout=pdf_timeout, tmp_dir=work_dir
        )
        if kind in {"empty", "error", "timeout"}:
            return candidate, kind, src_sha256, None, "", "", "", note

        candidate_csv = work_dir / "candidate.csv"
        mfg_raw = vendor_name
        model_raw = inferred_model
        cat_raw = inferred_cat

        if kind == "webdyn_csv":
            ok, mfg_raw, model_raw, cat_raw = _normalize_existing_webdyn_csv(
                note, vendor_name, inferred_model, inferred_cat, candidate_csv
            )
            if not ok:
                return (
                    candidate,
                    "empty",
                    src_sha256,
                    None,
                    "",
                    "",
                    "",
                    "Existing Webdyn CSV yielded 0 valid registers",
                )
        else:
            cfg = GeneratorConfig(
                input_file=str(local_src),
                output=str(candidate_csv),
                manufacturer=_slug_vendor(mfg_raw),
                model=_slug_model(model_raw).replace("_", " "),
                protocol="Modbus",
                category=cat_raw,
                forced_write="True",
                strict_validation=False,
                encoding="utf-8",
            )
            if not run_generator(cfg, input_data=iter(rows)) or not candidate_csv.is_file():
                return (
                    candidate,
                    "rejected_generator",
                    src_sha256,
                    None,
                    "",
                    "",
                    "",
                    "Generator rejected extracted rows under strict schema check",
                )
            auto_fix_definition_file(
                candidate_csv,
                candidate_csv,
                auto_tag=True,
                normalize_legacy=True,
                deduplicate=True,
            )

        normalized_text = _force_strict_utf8_crlf(candidate_csv)
        reg_count = max(0, len([ln for ln in normalized_text.splitlines() if ln.strip()]) - 1)
        if reg_count <= 0:
            return (
                candidate,
                "empty",
                src_sha256,
                None,
                "",
                "",
                "",
                "Zero register rows after cleaning",
            )

        mfg_slug = _slug_vendor(mfg_raw)
        model_slug = _slug_model(model_raw)
        prefix = _prefix_for_category(cat_raw)
        named_csv = work_dir / f"{prefix}_{mfg_slug}_{model_slug}.csv"
        named_csv.write_bytes(candidate_csv.read_bytes())

        valid, issues = verify_file_pillars(named_csv, strict_crlf=True, check_filename=True)
        if not valid:
            return (
                candidate,
                "rejected_pillars",
                src_sha256,
                None,
                mfg_slug,
                model_slug,
                cat_raw,
                "; ".join(issues[:3])[:300],
            )

        # Verify WebdynSun INI compilation also succeeds cleanly before accepting
        test_ini = work_dir / f"{prefix}_{mfg_slug}_{model_slug}.ini"
        try:
            ini_ok, skipped = convert_sunpm_csv_to_webdynsun_ini(named_csv, test_ini)
            ini_valid, ini_issues = verify_webdynsun_ini(test_ini)
        except Exception as exc:
            return (
                candidate,
                "rejected_ini",
                src_sha256,
                None,
                mfg_slug,
                model_slug,
                cat_raw,
                f"INI conversion error: {exc}"[:240],
            )
        if not ini_ok or not ini_valid:
            return (
                candidate,
                "rejected_ini",
                src_sha256,
                None,
                mfg_slug,
                model_slug,
                cat_raw,
                "; ".join(ini_issues[:3])[:240],
            )

        note_suffix = f" (WebdynSun skipped {len(skipped)} non-numeric rows)" if skipped else ""
        return (
            candidate,
            "generated",
            src_sha256,
            named_csv.read_bytes(),
            mfg_slug,
            model_slug,
            cat_raw,
            f"OK ({reg_count} registers){note_suffix}",
        )


def generate_from_source(
    source_root: Path,
    output_root: Path,
    *,
    workers: int = 8,
    pdf_timeout: int = 25,
    max_pdf_mb: float = 25.0,
    all_pdfs: bool = False,
    max_files: int = 0,
    clean: bool = False,
) -> dict[str, Any]:
    """Generate WebdynSunPM and WebdynSun definitions from a read-only source directory."""
    output_root = _ensure_safe_output_path(source_root, output_root)
    output_names = ("WebdynSunPM", "WebdynSun", "GENERATION_REPORT.md", "generation_manifest.json")
    outputs = [ensure_local_output_path(output_root / name) for name in output_names]
    _silence_noisy_loggers()
    t_start = time.perf_counter()

    candidates, scan_stats = scan_source_tree(
        source_root,
        max_pdf_mb=max_pdf_mb,
        all_pdfs=all_pdfs,
        scan_workers=workers,
    )
    if max_files > 0:
        candidates = candidates[:max_files]

    if clean and output_root.exists():
        for target in outputs:
            if target.is_dir():
                shutil.rmtree(target)
            elif target.is_file():
                target.unlink()

    sunpm_root, sun_root, report_path, manifest_path = outputs
    sunpm_root.mkdir(parents=True, exist_ok=True)
    sun_root.mkdir(parents=True, exist_ok=True)

    seen_src_shas: dict[str, str] = {}
    seen_body_shas: dict[tuple[str, str], str] = {}
    used_rel_stems: set[tuple[str, str, str]] = set()
    entries: list[GenerationEntry] = []
    status_counts: dict[str, int] = defaultdict(int)
    vendor_counts: dict[str, int] = defaultdict(int)

    total_candidates = len(candidates)
    done_count = 0

    with ThreadPoolExecutor(max_workers=max(1, workers)) as pool:
        future_map = {
            pool.submit(_process_single_candidate, cand, pdf_timeout, output_root): cand
            for cand in candidates
        }
        for fut in as_completed(future_map):
            cand, status, src_sha, csv_bytes, mfg_slug, model_slug, cat_raw, detail = fut.result()
            done_count += 1
            if done_count % 100 == 0 or done_count == total_candidates:
                print(
                    f"[PROGRESS] {done_count}/{total_candidates} "
                    f"(generated={status_counts['generated']})",
                    flush=True,
                )
            if src_sha and src_sha in seen_src_shas:
                status_counts["dedup_source_sha256"] += 1
                entries.append(
                    GenerationEntry(
                        source_rel_path=cand.rel_path,
                        vendor=cand.vendor_folder,
                        ext=cand.ext,
                        size_bytes=cand.size_bytes,
                        source_sha256=src_sha,
                        status="dedup_source_sha256",
                        detail=f"Duplicate of {seen_src_shas[src_sha]}",
                    )
                )
                continue
            if src_sha:
                seen_src_shas[src_sha] = cand.rel_path

            if status != "generated" or csv_bytes is None:
                status_counts[status] += 1
                entries.append(
                    GenerationEntry(
                        source_rel_path=cand.rel_path,
                        vendor=cand.vendor_folder,
                        ext=cand.ext,
                        size_bytes=cand.size_bytes,
                        source_sha256=src_sha,
                        status=status,
                        detail=detail,
                    )
                )
                continue

            body_bytes = b"\r\n".join(csv_bytes.splitlines()[1:])
            body_sha = hashlib.sha256(body_bytes).hexdigest()
            body_key = (mfg_slug.lower(), body_sha)
            if body_key in seen_body_shas:
                status_counts["dedup_body"] += 1
                entries.append(
                    GenerationEntry(
                        source_rel_path=cand.rel_path,
                        vendor=mfg_slug,
                        ext=cand.ext,
                        size_bytes=cand.size_bytes,
                        source_sha256=src_sha,
                        status="dedup_body",
                        detail=f"Identical normalized register map to {seen_body_shas[body_key]}",
                    )
                )
                continue

            prefix = _prefix_for_category(cat_raw)
            final_model = model_slug
            stem = f"{prefix}_{mfg_slug}_{final_model}"
            stem_key = (mfg_slug.lower(), final_model.lower(), stem.lower())
            if stem_key in used_rel_stems:
                final_model = f"{model_slug}-{src_sha[:8]}"
                stem = f"{prefix}_{mfg_slug}_{final_model}"
                stem_key = (mfg_slug.lower(), final_model.lower(), stem.lower())
            used_rel_stems.add(stem_key)
            seen_body_shas[body_key] = f"{mfg_slug}/{final_model}/{stem}.csv"

            csv_out = ensure_local_output_path(sunpm_root / mfg_slug / final_model / f"{stem}.csv")
            ini_out = ensure_local_output_path(sun_root / mfg_slug / final_model / f"{stem}.ini")
            csv_out.parent.mkdir(parents=True, exist_ok=True)
            ini_out.parent.mkdir(parents=True, exist_ok=True)

            csv_out.write_bytes(csv_bytes)
            ok_pillars, pillar_issues = verify_file_pillars(
                csv_out, strict_crlf=True, check_filename=True
            )
            if not ok_pillars:
                csv_out.unlink(missing_ok=True)
                status_counts["rejected_pillars"] += 1
                entries.append(
                    GenerationEntry(
                        source_rel_path=cand.rel_path,
                        vendor=mfg_slug,
                        ext=cand.ext,
                        size_bytes=cand.size_bytes,
                        source_sha256=src_sha,
                        status="rejected_pillars",
                        detail="; ".join(pillar_issues[:3])[:300],
                    )
                )
                continue

            convert_sunpm_csv_to_webdynsun_ini(csv_out, ini_out)
            ini_valid, ini_issues = verify_webdynsun_ini(ini_out)
            if not ini_valid:
                csv_out.unlink(missing_ok=True)
                ini_out.unlink(missing_ok=True)
                status_counts["rejected_ini"] += 1
                entries.append(
                    GenerationEntry(
                        source_rel_path=cand.rel_path,
                        vendor=mfg_slug,
                        ext=cand.ext,
                        size_bytes=cand.size_bytes,
                        source_sha256=src_sha,
                        status="rejected_ini",
                        detail="; ".join(ini_issues[:3])[:300],
                    )
                )
                continue

            reg_count = max(0, len(csv_bytes.splitlines()) - 1)
            status_counts["generated"] += 1
            vendor_counts[mfg_slug] += 1
            entries.append(
                GenerationEntry(
                    source_rel_path=cand.rel_path,
                    vendor=mfg_slug,
                    ext=cand.ext,
                    size_bytes=cand.size_bytes,
                    source_sha256=src_sha,
                    status="generated",
                    detail=detail,
                    register_count=reg_count,
                    sunpm_csv=csv_out.relative_to(output_root).as_posix(),
                    webdynsun_ini=ini_out.relative_to(output_root).as_posix(),
                )
            )

    entries.sort(key=lambda e: e.source_rel_path.lower())

    elapsed_s = round(time.perf_counter() - t_start, 2)
    generated_pairs = status_counts.get("generated", 0)
    manifest = {
        "generated_at": datetime.now(UTC).isoformat(),
        "source_root": str(source_root),
        "elapsed_seconds": elapsed_s,
        "scan_stats": scan_stats,
        "candidates_processed": len(candidates),
        "status_counts": dict(sorted(status_counts.items())),
        "generated_pairs": generated_pairs,
        "vendors_count": len(vendor_counts),
        "vendor_counts": dict(sorted(vendor_counts.items())),
        "entries": [asdict(e) for e in entries],
    }

    with staged_text_output(str(manifest_path), encoding="utf-8") as fp:
        json.dump(manifest, fp, indent=2, ensure_ascii=False)
        fp.write("\n")

    report_lines = [
        "# Generated Definitions Report (WebdynSunPM & WebdynSun)",
        "",
        f"- **Source (read-only)**: `{source_root}`",
        f"- **Generated pairs (`WebdynSunPM/*.csv` + `WebdynSun/*.ini`)**: **{generated_pairs}** across **{len(vendor_counts)}** manufacturers",
        f"- **Elapsed time**: `{elapsed_s}s`",
        "",
        "## Status Breakdown",
        "",
        "| Status | Count |",
        "|---|---:|",
    ]
    for st_name, st_val in sorted(status_counts.items()):
        report_lines.append(f"| `{st_name}` | {st_val} |")

    report_lines.extend(
        [
            "",
            "## Manufacturers Generated",
            "",
            "| Manufacturer | Pairs |",
            "|---|---:|",
        ]
    )
    for v_name, v_val in sorted(vendor_counts.items()):
        report_lines.append(f"| `{v_name}` | {v_val} |")

    with staged_text_output(str(report_path), encoding="utf-8") as fp:
        fp.write("\n".join(report_lines) + "\n")

    return manifest


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Read-only batch generator from WDN manufacturer dataset into WebdynSunPM & WebdynSun directories."
    )
    parser.add_argument("--source", default=DEFAULT_SHARE_PATH, help="Read-only source root")
    parser.add_argument(
        "--output",
        default=str(DEFAULT_OUTPUT_DIR),
        help="Local output root for WebdynSunPM/, WebdynSun/, and reports",
    )
    parser.add_argument("--workers", type=int, default=8, help="Concurrent worker count")
    parser.add_argument("--pdf-timeout", type=int, default=25, help="Per-PDF timeout in seconds")
    parser.add_argument(
        "--max-pdf-mb", type=float, default=25.0, help="Skip PDF files larger than this size"
    )
    parser.add_argument(
        "--all-pdfs",
        action="store_true",
        help="Attempt extraction on all PDFs even without Modbus keywords in filename/path",
    )
    parser.add_argument("--max-files", type=int, default=0, help="Limit files processed (0 = all)")
    parser.add_argument(
        "--clean",
        action="store_true",
        help="Clean existing WebdynSunPM/WebdynSun subdirectories inside --output before run",
    )
    parser.add_argument("--_pdf-worker", nargs=2, metavar=("PDF", "JSON"), help=argparse.SUPPRESS)
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    if args._pdf_worker:
        return _run_pdf_worker(Path(args._pdf_worker[0]), Path(args._pdf_worker[1]))

    summary = generate_from_source(
        source_root=Path(args.source),
        output_root=Path(args.output),
        workers=args.workers,
        pdf_timeout=args.pdf_timeout,
        max_pdf_mb=args.max_pdf_mb,
        all_pdfs=bool(args.all_pdfs),
        max_files=args.max_files,
        clean=bool(args.clean),
    )
    print(
        f"[DONE] generated_pairs={summary['generated_pairs']} "
        f"vendors={summary['vendors_count']} "
        f"elapsed={summary['elapsed_seconds']}s"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
