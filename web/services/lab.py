#!/usr/bin/env python3
"""Web Studio v2 services: Virtual Modbus Lab, Side-by-Side Diff, and Quality Observatory."""

from __future__ import annotations

import csv
import io
import math
import os
import tempfile
import threading
from collections import OrderedDict
from pathlib import Path
from typing import Any

from fastapi import HTTPException

from DefFileGenerator.catalog_service import _infer_entry_metadata, resolve_companion_ini_path
from DefFileGenerator.core.compiler import compute_quality_scorecard
from DefFileGenerator.core.models import MAX_DOCUMENT_INPUT_BYTES
from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import decode_definition_bytes, reject_nul_bytes, staged_text_output
from DefFileGenerator.virtual_lab.fault_injection import (
    EXCEPTION_CODES,
    FaultInjector,
    FaultMode,
    FaultRule,
)
from DefFileGenerator.virtual_lab.modbus_sim import (
    VirtualModbusServer,
    build_unit_from_csv,
    poll_sunpm_csv,
    verify_definition_loopback,
)
from DefFileGenerator.webdynsun_ini import (
    analyze_webdynsun_ini,
    convert_sunpm_csv_to_webdynsun_ini,
)
from web.middleware import MAX_EDIT_BYTES, MAX_WEB_REGISTERS
from web.schemas import LibrarySource
from web.services.hooks import app_override
from web.services.library_cache import (
    _ensure_library_path_contained,
    _resolve_library_definition,
    _scan_definition_entries,
)

_MAX_LAB_REGISTERS = 500
_MAX_LAB_DELAY_S = 2.0
_MAX_DIFF_BYTES = MAX_EDIT_BYTES

_FAULT_DESCRIPTIONS: dict[FaultMode, str] = {
    FaultMode.NONE: "Normal closed-loop simulation without injected faults.",
    FaultMode.TIMEOUT: "Delay response and optionally drop Modbus TCP reply (simulated timeout).",
    FaultMode.ILLEGAL_FUNCTION: "Return Modbus exception 0x01 (Illegal Function).",
    FaultMode.ILLEGAL_DATA_ADDRESS: "Return Modbus exception 0x02 (Illegal Data Address).",
    FaultMode.ILLEGAL_DATA_VALUE: "Return Modbus exception 0x03 (Illegal Data Value).",
    FaultMode.SLAVE_DEVICE_FAILURE: "Return Modbus exception 0x04 (Slave Device Failure).",
    FaultMode.TRUNCATED_FRAME: "Send truncated Modbus TCP ADU frame and close socket.",
    FaultMode.TID_MISMATCH: "Corrupt MBAP Transaction Identifier in response.",
    FaultMode.ENDIAN_SWAP_FAULT: "Invert word/byte order on wire response.",
    FaultMode.OFFSET_PLUS_ONE_SKEW: "Shift register lookup address by +1 (N vs N+1 off-by-one).",
    FaultMode.SENTINEL_NAN: "Inject NaN / 0xFFFF sentinel words into numeric responses.",
}

MAX_QUALITY_CACHE_ENTRIES = 2048
_QUALITY_CACHE_LOCK = threading.Lock()
_QUALITY_CACHE: OrderedDict[str, tuple[int, int, dict[str, Any]]] = OrderedDict()


def clear_quality_cache() -> None:
    """Clear the cached Catalog Quality Observatory entries."""
    with _QUALITY_CACHE_LOCK:
        _QUALITY_CACHE.clear()


def list_fault_modes() -> list[dict[str, Any]]:
    """Return all deterministic Virtual Modbus fault-injection modes."""
    modes: list[dict[str, Any]] = []
    for mode in FaultMode:
        exc_code = EXCEPTION_CODES.get(mode)
        modes.append(
            {
                "mode": mode.value,
                "label": mode.value.replace("_", " ").title(),
                "description": _FAULT_DESCRIPTIONS.get(mode, mode.value),
                "exception_code": f"0x{exc_code:02X}" if exc_code is not None else None,
            }
        )
    return modes


def _decode_text_bytes_strict(raw: bytes, label: str) -> str:
    try:
        return decode_definition_bytes(raw, label)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


def _resolve_definition_csv_text(
    *,
    source: LibrarySource | None,
    filename: str | None,
    relative_path: str | None,
    csv_content: str | None,
    label_fallback: str,
) -> tuple[str, str]:
    """Load definition CSV text safely from either a confined catalog entry or inline payload."""
    if csv_content is not None and csv_content.strip():
        try:
            reject_nul_bytes(csv_content, "Definition CSV")
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        try:
            encoded = csv_content.encode("utf-8", errors="strict")
        except UnicodeEncodeError as exc:
            raise HTTPException(
                status_code=400, detail="Definition CSV contains invalid Unicode characters."
            ) from exc
        if len(encoded) > _MAX_DIFF_BYTES:
            raise HTTPException(
                status_code=413, detail="Definition CSV payload exceeds size limit."
            )
        return csv_content, (filename or label_fallback)
    if filename:
        resolve_fn = app_override("_resolve_library_definition", _resolve_library_definition)
        contain_fn = app_override("_ensure_library_path_contained", _ensure_library_path_contained)
        resolved = contain_fn(resolve_fn(filename, source, relative_path))
        if resolved.stat().st_size > _MAX_DIFF_BYTES:
            raise HTTPException(status_code=413, detail="Definition CSV file exceeds size limit.")
        return _decode_text_bytes_strict(resolved.read_bytes(), "Definition CSV"), resolved.name
    raise HTTPException(
        status_code=400,
        detail="Provide either a catalog filename or inline csv_content.",
    )


def run_virtual_lab_simulation(
    *,
    source: LibrarySource | None = None,
    filename: str | None = None,
    relative_path: str | None = None,
    csv_content: str | None = None,
    unit_id: int = 1,
    max_registers: int = 100,
    verify_ini: bool = True,
    fault_spec: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Run bounded VirtualModbusServer closed-loop verification strictly on 127.0.0.1 loopback."""
    if not (1 <= unit_id <= 247):
        raise HTTPException(status_code=400, detail="unit_id must be between 1 and 247.")
    if not (1 <= max_registers <= _MAX_LAB_REGISTERS):
        raise HTTPException(
            status_code=400,
            detail=f"max_registers must be between 1 and {_MAX_LAB_REGISTERS}.",
        )

    csv_text, label = _resolve_definition_csv_text(
        source=source,
        filename=filename,
        relative_path=relative_path,
        csv_content=csv_content,
        label_fallback="inline_definition.csv",
    )

    fault_mode = FaultMode.NONE
    injector: FaultInjector | None = None
    if fault_spec is not None:
        raw_mode = str(fault_spec.get("mode") or "none").strip().lower()
        try:
            fault_mode = FaultMode(raw_mode)
        except ValueError as exc:
            raise HTTPException(
                status_code=400, detail=f"Unsupported fault mode: {raw_mode!r}"
            ) from exc
        raw_delay = fault_spec.get("delay_s", 0.1)
        if isinstance(raw_delay, bool):
            raise HTTPException(
                status_code=400,
                detail=f"delay_s must be a finite number between 0.0 and {_MAX_LAB_DELAY_S}.",
            )
        try:
            delay_s = float(raw_delay)
        except (TypeError, ValueError) as exc:
            raise HTTPException(
                status_code=400,
                detail=f"delay_s must be a finite number between 0.0 and {_MAX_LAB_DELAY_S}.",
            ) from exc
        if not math.isfinite(delay_s) or delay_s < 0.0 or delay_s > _MAX_LAB_DELAY_S:
            raise HTTPException(
                status_code=400,
                detail=f"delay_s must be between 0.0 and {_MAX_LAB_DELAY_S}.",
            )
        if fault_mode != FaultMode.NONE:
            try:
                rule = FaultRule(
                    mode=fault_mode,
                    fc=fault_spec.get("fc"),
                    address=fault_spec.get("address"),
                    unit_id=fault_spec.get("unit_id"),
                    trigger_on_call=int(fault_spec.get("trigger_on_call", 1)),
                    repeat=fault_spec.get("repeat", 1),
                    delay_s=delay_s,
                    drop_response=True,
                )
            except (TypeError, ValueError) as exc:
                raise HTTPException(status_code=400, detail=f"Invalid fault rule: {exc}") from exc
            injector = FaultInjector(rules=[rule])

    with tempfile.TemporaryDirectory(prefix="dfg_weblab_") as tmp_dir:
        tmp_root = Path(tmp_dir)
        csv_path = tmp_root / "lab_definition.csv"
        with staged_text_output(csv_path, encoding="utf-8") as fp:
            fp.write(csv_text.lstrip("\ufeff"))

        report = Generator().validate_csv_detailed(str(csv_path), strict=False)
        if report.register_count <= 0:
            raise HTTPException(status_code=400, detail="Definition contains no valid registers.")
        if report.register_count > MAX_WEB_REGISTERS:
            raise HTTPException(status_code=400, detail="Definition exceeds register limit.")

        ini_path: Path | None = None
        if verify_ini:
            candidate_ini = tmp_root / "lab_definition.ini"
            try:
                try:
                    convert_sunpm_csv_to_webdynsun_ini(
                        csv_path, candidate_ini, split_64bit=True, optimize=True
                    )
                except ValueError:
                    convert_sunpm_csv_to_webdynsun_ini(
                        csv_path, candidate_ini, split_64bit=False, optimize=True
                    )
                if candidate_ini.is_file():
                    ini_path = candidate_ini
            except (OSError, ValueError):
                ini_path = None

        try:
            synth = build_unit_from_csv(
                csv_path,
                ini_path=ini_path,
                unit_id=unit_id,
                max_registers=max_registers,
                skip_non_numeric=True,
            )
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=f"Simulation setup error: {exc}") from exc

        mismatches: list[str] = []
        csv_verified = 0
        ini_verified = 0
        skipped_non_numeric = 0
        passed = False
        sample_values: dict[str, Any] = {}
        bound_port = 0

        with VirtualModbusServer({unit_id: synth.unit}, port=0, fault_injector=injector) as server:
            bound_port = server.port
            try:
                loop_res = verify_definition_loopback(
                    csv_path,
                    ini_path,
                    max_registers=max_registers,
                    skip_non_numeric=True,
                    server=server,
                    unit_id=unit_id,
                )
                passed = bool(loop_res.get("passed", False))
                csv_verified = int(loop_res.get("csv_signals_verified", 0))
                ini_verified = int(loop_res.get("ini_signals_verified", 0))
                skipped_non_numeric = int(loop_res.get("skipped_non_numeric", 0))
                mismatches = list(loop_res.get("mismatches", []))
            except (RuntimeError, TimeoutError, OSError, EOFError, ValueError) as exc:
                passed = False
                mismatches = [str(exc)]

            if fault_mode == FaultMode.NONE and passed:
                try:
                    polled = poll_sunpm_csv(
                        csv_path,
                        server.host,
                        server.port,
                        unit_id=unit_id,
                        timeout=1.0,
                        skip_non_numeric=True,
                        max_registers=min(max_registers, 25),
                    )
                    for k, v in list(polled.items())[:25]:
                        sample_values[k] = round(v, 4) if isinstance(v, float) else v
                except (RuntimeError, TimeoutError, OSError, EOFError, ValueError):
                    pass

        fault_events = injector.history if injector is not None else []
        return {
            "success": True,
            "passed": passed,
            "label": label,
            "host": "127.0.0.1",
            "port": bound_port,
            "unit_id": unit_id,
            "csv_signals_verified": csv_verified,
            "ini_signals_verified": ini_verified,
            "skipped_non_numeric": skipped_non_numeric,
            "skipped_count": synth.skipped_count,
            "mismatches": mismatches[:25],
            "fault_mode": fault_mode.value,
            "fault_events": fault_events[:50],
            "sample_values": sample_values,
        }


def _parse_csv_for_diff(csv_text: str) -> tuple[str, list[dict[str, str]]]:
    rows = [
        r
        for r in csv.reader(io.StringIO(csv_text.lstrip("\ufeff"), newline=""), delimiter=";")
        if r and any(cell.strip() for cell in r)
    ]
    if not rows:
        return "", []
    header = ";".join(rows[0])
    parsed: list[dict[str, str]] = []
    for cols in rows[1:]:
        padded = list(cols) + [""] * max(0, 11 - len(cols))
        parsed.append(
            {
                "index": padded[0].strip(),
                "reg_type": padded[1].strip(),
                "address": padded[2].strip(),
                "data_type": padded[3].strip(),
                "operation": padded[4].strip(),
                "name": padded[5].strip(),
                "tag": padded[6].strip(),
                "factor": padded[7].strip(),
                "offset": padded[8].strip(),
                "unit": padded[9].strip(),
                "action": padded[10].strip(),
            }
        )
    return header, parsed


def compute_definition_diff(
    *,
    left_source: LibrarySource | None = None,
    left_filename: str | None = None,
    left_relative_path: str | None = None,
    left_csv: str | None = None,
    right_source: LibrarySource | None = None,
    right_filename: str | None = None,
    right_relative_path: str | None = None,
    right_csv: str | None = None,
) -> dict[str, Any]:
    """Compute a side-by-side semantic register diff between two catalog files or CSVs."""
    left_text, left_label = _resolve_definition_csv_text(
        source=left_source,
        filename=left_filename,
        relative_path=left_relative_path,
        csv_content=left_csv,
        label_fallback="left.csv",
    )
    right_text, right_label = _resolve_definition_csv_text(
        source=right_source,
        filename=right_filename,
        relative_path=right_relative_path,
        csv_content=right_csv,
        label_fallback="right.csv",
    )

    left_header, left_regs = _parse_csv_for_diff(left_text)
    right_header, right_regs = _parse_csv_for_diff(right_text)

    def _reg_key(reg: dict[str, str], seen: dict[tuple[str, str], int]) -> tuple[str, str, int]:
        base = (reg["reg_type"], reg["address"])
        occ = seen.get(base, 0)
        seen[base] = occ + 1
        return (base[0], base[1], occ)

    left_seen: dict[tuple[str, str], int] = {}
    right_seen: dict[tuple[str, str], int] = {}
    left_map = {_reg_key(r, left_seen): r for r in left_regs}
    right_map = {_reg_key(r, right_seen): r for r in right_regs}

    compare_fields = (
        "reg_type",
        "address",
        "data_type",
        "operation",
        "name",
        "tag",
        "factor",
        "offset",
        "unit",
        "action",
    )
    added_registers: list[dict[str, Any]] = []
    removed_registers: list[dict[str, Any]] = []
    modified_registers: list[dict[str, Any]] = []
    line_diff: list[dict[str, Any]] = []
    unchanged = 0

    all_keys: list[tuple[str, str, int]] = list(left_map.keys())
    for k in right_map:
        if k not in left_map:
            all_keys.append(k)

    for key in all_keys[:1000]:
        l_row = left_map.get(key)
        r_row = right_map.get(key)
        if l_row is None and r_row is not None:
            added_registers.append(r_row)
            line_diff.append({"status": "added", "left": None, "right": r_row, "changes": {}})
        elif r_row is None and l_row is not None:
            removed_registers.append(l_row)
            line_diff.append({"status": "removed", "left": l_row, "right": None, "changes": {}})
        elif l_row is not None and r_row is not None:
            changes = {
                fld: [l_row[fld], r_row[fld]] for fld in compare_fields if l_row[fld] != r_row[fld]
            }
            if changes:
                modified_registers.append(
                    {
                        "reg_type": r_row["reg_type"],
                        "address": r_row["address"],
                        "name": r_row["name"],
                        "changes": changes,
                    }
                )
                line_diff.append(
                    {"status": "modified", "left": l_row, "right": r_row, "changes": changes}
                )
            else:
                unchanged += 1
                line_diff.append({"status": "equal", "left": l_row, "right": r_row, "changes": {}})

    return {
        "success": True,
        "left_label": left_label,
        "right_label": right_label,
        "summary": {
            "left_count": len(left_regs),
            "right_count": len(right_regs),
            "added": len(added_registers),
            "removed": len(removed_registers),
            "modified": len(modified_registers),
            "unchanged": unchanged,
        },
        "header_changed": left_header != right_header,
        "old_header": left_header,
        "new_header": right_header,
        "added_registers": added_registers[:500],
        "removed_registers": removed_registers[:500],
        "modified_registers": modified_registers[:500],
        "line_diff": line_diff[:1000],
    }


def compute_catalog_quality(
    target_dir: Path,
    *,
    catalog_label: str,
    source_name: str,
    limit: int | None = None,
) -> dict[str, Any]:
    """Compute QualityScorecard metrics across all definitions in a catalog directory."""
    if not target_dir.is_dir():
        return {
            "success": True,
            "catalog_dir": catalog_label,
            "total_definitions": 0,
            "average_score": 0.0,
            "average_tag_coverage_pct": 0.0,
            "grade_distribution": {},
            "entries": [],
        }

    scanned = _scan_definition_entries(target_dir)
    resolved_target_dir = os.path.normcase(os.path.realpath(target_dir))
    prefix_sep = resolved_target_dir.rstrip(os.sep) + os.sep
    active_keys = {
        os.path.normcase(os.path.realpath(filepath))
        for filepath, _entry_name, _mtime_ns, _size_bytes in scanned
    }
    with _QUALITY_CACHE_LOCK:
        stale_keys = [
            key for key in _QUALITY_CACHE if key.startswith(prefix_sep) and key not in active_keys
        ]
        for key in stale_keys:
            del _QUALITY_CACHE[key]

    if limit is not None and limit > 0:
        scanned = scanned[:limit]

    gen = Generator()
    entries: list[dict[str, Any]] = []
    grade_dist: dict[str, int] = {"A+": 0, "A": 0, "B": 0, "C": 0, "D": 0, "F": 0}
    score_sum = 0
    tag_cov_sum = 0.0

    for filepath, _entry_name, mtime_ns, size_bytes in scanned:
        cache_key = os.path.normcase(os.path.realpath(filepath))
        entry: dict[str, Any] | None = None
        with _QUALITY_CACHE_LOCK:
            cached = _QUALITY_CACHE.get(cache_key)
            if cached is not None and cached[0] == mtime_ns and cached[1] == size_bytes:
                _QUALITY_CACHE.move_to_end(cache_key)
                entry = dict(cached[2])
        if entry is None:
            csv_path = Path(filepath)
            try:
                if csv_path.stat().st_size > MAX_DOCUMENT_INPUT_BYTES:
                    continue
                prefix, _category, mfg, model, _reg_count = _infer_entry_metadata(
                    csv_path, target_dir
                )
                csv_text = _decode_text_bytes_strict(csv_path.read_bytes(), "Definition CSV")
            except (OSError, ValueError, HTTPException):
                continue
            report = gen.validate_csv_detailed(str(csv_path), strict=True)
            ini_stats: dict[str, Any] | None = None
            try:
                ini_path = resolve_companion_ini_path(csv_path)
                if ini_path.is_file() and ini_path.stat().st_size <= MAX_DOCUMENT_INPUT_BYTES:
                    ini_stats = analyze_webdynsun_ini(
                        _decode_text_bytes_strict(ini_path.read_bytes(), "Companion INI")
                    )
            except (OSError, ValueError, HTTPException):
                ini_stats = None

            sc = compute_quality_scorecard(csv_text, report, ini_stats=ini_stats)
            entry = {
                "filename": csv_path.name,
                "relative_path": csv_path.relative_to(target_dir).as_posix(),
                "source": source_name,
                "manufacturer": mfg,
                "model": model,
                "prefix": prefix,
                "register_count": int(sc.metrics.get("register_count", 0)),
                "score": sc.score,
                "grade": sc.grade,
                "dimensions": sc.dimensions,
                "tag_coverage_pct": float(sc.metrics.get("tag_coverage_pct", 0.0)),
                "canonical_tag_pct": float(sc.metrics.get("canonical_tag_pct", 0.0)),
                "ini_packing_efficiency_pct": sc.metrics.get("ini_packing_efficiency_pct"),
            }
            max_entries = max(0, int(MAX_QUALITY_CACHE_ENTRIES))
            with _QUALITY_CACHE_LOCK:
                _QUALITY_CACHE[cache_key] = (mtime_ns, size_bytes, entry)
                _QUALITY_CACHE.move_to_end(cache_key)
                while len(_QUALITY_CACHE) > max_entries:
                    _QUALITY_CACHE.popitem(last=False)

        entries.append(entry)
        grade = str(entry["grade"])
        grade_dist[grade] = grade_dist.get(grade, 0) + 1
        score_sum += int(entry["score"])
        tag_cov_sum += float(entry["tag_coverage_pct"])

    total = len(entries)
    return {
        "success": True,
        "catalog_dir": catalog_label,
        "total_definitions": total,
        "average_score": round(score_sum / total, 1) if total else 0.0,
        "average_tag_coverage_pct": round(tag_cov_sum / total, 1) if total else 0.0,
        "grade_distribution": grade_dist,
        "entries": entries,
    }


__all__ = [
    "MAX_QUALITY_CACHE_ENTRIES",
    "clear_quality_cache",
    "compute_catalog_quality",
    "compute_definition_diff",
    "list_fault_modes",
    "run_virtual_lab_simulation",
]
