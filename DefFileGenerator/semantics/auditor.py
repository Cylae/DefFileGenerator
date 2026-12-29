"""Definition CSV enrichment, semantic audit, and auto-correction engine."""

from __future__ import annotations

import bisect
import csv
import io
from collections.abc import Callable
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path
from typing import Any

from DefFileGenerator.core.models import MAX_DOCUMENT_INPUT_BYTES
from DefFileGenerator.core.types_and_addresses import (
    bit_slice,
    get_register_count,
    normalize_address_val,
)
from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import (
    decode_definition_bytes,
    iter_definition_csvs,
    staged_text_output,
)

from .metrology import validate_tag_metrology
from .rules import infer_sunpm_tag
from .tags import (
    SUNPM_LEGACY_TO_CANONICAL,
    DatasetKnowledge,
    is_canonical_sunpm_tag,
    normalize_tag_to_sunpm,
)
from .trainer import get_active_knowledge

_WHOLE_PARENT_BASES = frozenset({"U16", "I16", "U32", "I32"})
_VALID_MODBUS_FCS = frozenset({"1", "2", "3", "4"})


@dataclass
class DefinitionAuditIssue:
    line: int
    severity: str
    code: str
    field: str
    message: str
    suggestion: str = ""


@dataclass
class DefinitionAuditReport:
    filepath: str
    is_valid: bool
    register_count: int
    issues: list[DefinitionAuditIssue] = field(default_factory=list)
    stats: dict[str, int] = field(default_factory=dict)

    @property
    def errors(self) -> list[DefinitionAuditIssue]:
        return [i for i in self.issues if i.severity == "ERROR"]

    @property
    def warnings(self) -> list[DefinitionAuditIssue]:
        return [i for i in self.issues if i.severity == "WARNING"]

    @property
    def infos(self) -> list[DefinitionAuditIssue]:
        return [i for i in self.issues if i.severity == "INFO"]


def _read_definition_csv_rows(path: Path) -> list[list[str]]:
    if path.stat().st_size > MAX_DOCUMENT_INPUT_BYTES:
        raise ValueError(
            f"Definition file '{path}' exceeds maximum allowed size ({MAX_DOCUMENT_INPUT_BYTES} bytes)."
        )
    text = decode_definition_bytes(path.read_bytes(), f"definition file '{path}'")
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=";")
    return [r for r in reader if r and any(r)]


def enrich_definition_rows(
    rows: list[dict[str, Any]],
    equipment_type: str = "Inverter",
    overwrite_existing: bool = False,
    normalize_legacy: bool = True,
    *,
    infer_fn: Callable[..., str] | None = None,
) -> int:
    """Enrich definition register dictionaries by populating or normalizing 'Tag'."""
    infer_cb = infer_fn or infer_sunpm_tag
    initial_tags = [str(row.get("Tag") or "").strip() for row in rows]
    seen_tags: set[str] = set()

    if not overwrite_existing:
        for row in rows:
            existing_tag = str(row.get("Tag") or "").strip()
            if not existing_tag:
                continue
            target_tag = existing_tag
            if normalize_legacy:
                norm_tag = normalize_tag_to_sunpm(existing_tag)
                if norm_tag and norm_tag not in seen_tags:
                    target_tag = norm_tag
                    seen_tags.add(target_tag)
                else:
                    target_tag = ""
            else:
                if existing_tag not in seen_tags:
                    seen_tags.add(existing_tag)
                else:
                    target_tag = ""
            row["Tag"] = target_tag

    for row in rows:
        existing_tag = str(row.get("Tag") or "").strip()
        if existing_tag and not overwrite_existing:
            continue
        var_name = str(row.get("Name", "") or row.get("Variable", "")).strip()
        fc = str(row.get("RegisterType") or row.get("Info1") or "").strip()
        dtype = str(row.get("Type") or row.get("Info3") or "").strip()
        unit = str(row.get("Unit") or "").strip()
        action = str(row.get("Action") or "").strip()
        inferred = infer_cb(
            variable_name=var_name,
            existing_tag="" if overwrite_existing else existing_tag,
            equipment_type=equipment_type,
            normalize_existing=normalize_legacy,
        )
        if inferred.startswith("CMD_") and not (
            fc in {"1", "3", "Coil", "Holding Register"} and action in {"", "0", "1"}
        ):
            inferred = ""
        if (
            inferred
            and not validate_tag_metrology(
                inferred, unit=unit, dtype=dtype, fc=fc, action=action, name=var_name
            ).is_valid
        ):
            inferred = ""
        target_tag = ""
        if inferred and inferred not in seen_tags:
            target_tag = inferred
            seen_tags.add(target_tag)
        row["Tag"] = target_tag

    return sum(
        1
        for orig, row in zip(initial_tags, rows, strict=True)
        if str(row.get("Tag") or "").strip() != orig
    )


def enrich_definition_file(
    input_path: str,
    output_path: str | None = None,
    equipment_type: str = "",
    overwrite_existing: bool = False,
    normalize_legacy: bool = True,
    *,
    infer_fn: Callable[..., str] | None = None,
) -> int:
    """Read a WebdynSunPM definition CSV, infer missing/legacy tags, and write atomically."""
    infer_cb = infer_fn or infer_sunpm_tag
    in_p = Path(input_path)
    out_p = Path(output_path) if output_path else in_p

    lines = _read_definition_csv_rows(in_p)
    if not lines:
        return 0

    header = lines[0]
    detected_type = equipment_type or (header[1] if len(header) > 1 else "Inverter")

    initial_tags = [row[6].strip() if len(row) >= 7 else "" for row in lines[1:]]
    seen_tags: set[str] = set()
    rows_out = [header, *[list(row) for row in lines[1:]]]

    if not overwrite_existing:
        for row in rows_out[1:]:
            if len(row) < 7:
                continue
            existing_tag = row[6].strip()
            if not existing_tag:
                continue
            target_tag = existing_tag
            if normalize_legacy:
                norm_tag = normalize_tag_to_sunpm(existing_tag)
                if norm_tag and norm_tag not in seen_tags:
                    target_tag = norm_tag
                    seen_tags.add(target_tag)
                else:
                    target_tag = ""
            else:
                if existing_tag not in seen_tags:
                    seen_tags.add(existing_tag)
                else:
                    target_tag = ""
            row[6] = target_tag

    for row in rows_out[1:]:
        if len(row) < 7:
            continue
        existing_tag = row[6].strip()
        if existing_tag and not overwrite_existing:
            continue
        fc = row[1].strip() if len(row) > 1 else ""
        dtype = row[3].strip() if len(row) > 3 else ""
        var_name = row[5].strip() if len(row) > 5 else ""
        unit = row[9].strip() if len(row) > 9 else ""
        action = row[10].strip() if len(row) > 10 else ""
        inferred = infer_cb(
            variable_name=var_name,
            existing_tag="" if overwrite_existing else existing_tag,
            equipment_type=detected_type,
            normalize_existing=normalize_legacy,
        )
        if inferred.startswith("CMD_") and not (fc in {"1", "3"} and action in {"0", "1"}):
            inferred = ""
        if (
            inferred
            and not validate_tag_metrology(
                inferred, unit=unit, dtype=dtype, fc=fc, action=action, name=var_name
            ).is_valid
        ):
            inferred = ""
        target_tag = ""
        if inferred and inferred not in seen_tags:
            target_tag = inferred
            seen_tags.add(target_tag)
        row[6] = target_tag

    modified = sum(
        1
        for orig, row in zip(initial_tags, rows_out[1:], strict=True)
        if len(row) >= 7 and row[6].strip() != orig
    )

    with staged_text_output(str(out_p)) as out_f:
        writer = csv.writer(out_f, delimiter=";", lineterminator="\r\n")
        writer.writerows(rows_out)

    return modified


def audit_csv_overlaps(
    rows: list[list[str]],
    *,
    strict_overlap: bool = False,
) -> list[DefinitionAuditIssue]:
    """Classify register address overlaps into genuine ADDRESS_OVERLAP vs VALID_BITFIELD_VIEW."""
    if not rows or len(rows) < 2:
        return []

    usage_by_fc: dict[str, dict[str, Any]] = {}
    overlap_issues: list[DefinitionAuditIssue] = []

    for line_num, row in enumerate(rows[1:], start=2):
        if not row or not any(row) or len(row) != 11:
            continue
        fc = row[1].strip()
        if fc not in _VALID_MODBUS_FCS:
            continue
        addr_str = row[2].strip()
        dtype_u = row[3].strip().upper()
        name = row[5].strip()
        try:
            start_addr = int(normalize_address_val(addr_str.split("_")[0]))
        except (ValueError, TypeError):
            continue
        if start_addr < 0:
            continue
        reg_count = get_register_count(dtype_u, addr_str)
        if reg_count <= 0:
            continue
        end_addr = start_addr + reg_count - 1

        bs = bit_slice(addr_str, dtype_u)
        is_subword = (bs is not None) and ((bs[1] - bs[0] + 1) < 16)
        base_dtype = dtype_u.removesuffix("_WB").removesuffix("_W").removesuffix("_B")
        is_whole_parent = (
            (bs is None) and (base_dtype in _WHOLE_PARENT_BASES) and ("_" not in addr_str)
        )

        usage = usage_by_fc.setdefault(fc, {"intervals": [], "max_len": 0})
        intervals: list[tuple[Any, ...]] = usage["intervals"]
        max_len: int = usage["max_len"]

        idx = bisect.bisect_left(intervals, (start_addr,))
        candidates: list[tuple[Any, ...]] = []
        for j in range(idx, len(intervals)):
            entry = intervals[j]
            if entry[0] > end_addr:
                break
            candidates.append(entry)
        for j in range(idx - 1, -1, -1):
            entry = intervals[j]
            if start_addr - entry[0] > max_len:
                break
            candidates.append(entry)

        genuine_hits: list[tuple[int, str, str]] = []
        bitfield_hits: list[tuple[int, str, str]] = []

        for entry in candidates:
            u_start, u_end, u_line, u_name, u_addr, u_bs, u_sub, u_whole = entry
            if max(start_addr, u_start) > min(end_addr, u_end):
                continue
            if is_subword and u_sub:
                assert bs is not None and u_bs is not None
                if start_addr == u_start and max(bs[0], u_bs[0]) <= min(bs[1], u_bs[1]):
                    genuine_hits.append((u_line, u_name, u_addr))
                continue
            if (is_subword and u_whole) or (is_whole_parent and u_sub):
                bitfield_hits.append((u_line, u_name, u_addr))
            else:
                genuine_hits.append((u_line, u_name, u_addr))

        if genuine_hits:
            u_line, u_name, u_addr = min(genuine_hits, key=lambda item: item[0])
            overlap_issues.append(
                DefinitionAuditIssue(
                    line=line_num,
                    severity="ERROR" if strict_overlap else "WARNING",
                    code="ADDRESS_OVERLAP",
                    field="Info2",
                    message=(
                        f"Line {line_num}: Address overlap detected for '{name}' at {addr_str} "
                        f"(collides with '{u_name}' at {u_addr}, line {u_line})."
                    ),
                )
            )
        elif bitfield_hits:
            u_line, u_name, u_addr = min(bitfield_hits, key=lambda item: item[0])
            overlap_issues.append(
                DefinitionAuditIssue(
                    line=line_num,
                    severity="INFO",
                    code="VALID_BITFIELD_VIEW",
                    field="Info2",
                    message=(
                        f"Line {line_num}: Bitfield/byte view '{name}' ({addr_str}) shares base "
                        f"register with '{u_name}' ({u_addr}, line {u_line})."
                    ),
                )
            )

        bisect.insort(
            intervals,
            (
                start_addr,
                end_addr,
                line_num,
                name,
                addr_str,
                bs,
                is_subword,
                is_whole_parent,
            ),
        )
        if reg_count > max_len:
            usage["max_len"] = reg_count

    return overlap_issues


def audit_definition_file(
    filepath: str | Path,
    strict_overlap: bool = False,
    strict_actions: bool = False,
    knowledge: DatasetKnowledge | None = None,
    *,
    _infer: Callable[[str, str], str] | None = None,
) -> DefinitionAuditReport:
    """Audit a WebdynSunPM definition CSV file for schema, tags, units, and actions."""
    p = Path(filepath)
    if not p.is_file():
        return DefinitionAuditReport(
            filepath=str(p),
            is_valid=False,
            register_count=0,
            issues=[
                DefinitionAuditIssue(
                    line=0,
                    severity="ERROR",
                    code="FILE_NOT_FOUND",
                    field="filepath",
                    message=f"Definition file not found: {p}",
                )
            ],
            stats={"errors": 1, "warnings": 0, "infos": 0, "registers": 0},
        )

    issues: list[DefinitionAuditIssue] = []
    seen_rows: dict[tuple[str, str, str, str], int] = {}
    gen = Generator()

    gen_report = gen.validate_csv_detailed(
        str(p), strict=False, strict_overlap=False, check_overlap=False
    )
    for issue in gen_report.issues:
        issues.append(
            DefinitionAuditIssue(
                line=issue.line,
                severity=issue.severity,
                code=issue.code,
                field=issue.field,
                message=issue.message,
            )
        )

    total_registers = gen_report.register_count

    try:
        rows = _read_definition_csv_rows(p)
        if not rows or not any(rows[0]) or len(rows[0]) < 2:
            return DefinitionAuditReport(
                filepath=str(p),
                is_valid=False,
                register_count=0,
                issues=issues,
                stats={
                    "errors": sum(1 for i in issues if i.severity == "ERROR"),
                    "warnings": 0,
                    "infos": 0,
                    "registers": 0,
                },
            )
        issues.extend(audit_csv_overlaps(rows, strict_overlap=strict_overlap))
        header = rows[0]
        eq_type = header[1].strip() if len(header) > 1 else "Inverter"

        for line_num, row in enumerate(rows[1:], start=2):
            if not row or not any(row) or len(row) < 7:
                continue

            fc = row[1].strip() if len(row) > 1 else ""
            addr = row[2].strip() if len(row) > 2 else ""
            dtype = row[3].strip().upper() if len(row) > 3 else ""
            name = row[5].strip() if len(row) > 5 else ""
            tag = row[6].strip() if len(row) > 6 else ""
            unit = row[9].strip() if len(row) > 9 else ""
            action = row[10].strip() if len(row) > 10 else ""

            row_key = (fc, addr, dtype, name)
            if row_key in seen_rows:
                issues.append(
                    DefinitionAuditIssue(
                        line=line_num,
                        severity="WARNING",
                        code="DUPLICATE_ROW",
                        field="row",
                        message=f"Line {line_num}: Duplicate register entry (previously at line {seen_rows[row_key]}).",
                    )
                )
            else:
                seen_rows[row_key] = line_num

            if tag:
                if tag in SUNPM_LEGACY_TO_CANONICAL:
                    canonical = SUNPM_LEGACY_TO_CANONICAL[tag]
                    issues.append(
                        DefinitionAuditIssue(
                            line=line_num,
                            severity="WARNING",
                            code="LEGACY_TAG",
                            field="Tag",
                            message=f"Line {line_num}: Legacy tag '{tag}' should be normalized to SunPM '{canonical}'.",
                            suggestion=canonical,
                        )
                    )
                elif not is_canonical_sunpm_tag(tag):
                    issues.append(
                        DefinitionAuditIssue(
                            line=line_num,
                            severity="INFO",
                            code="CUSTOM_TAG",
                            field="Tag",
                            message=f"Line {line_num}: Non-canonical SunPM tag '{tag}'.",
                        )
                    )
            else:
                inferred = (
                    _infer(name, eq_type)
                    if _infer is not None
                    else infer_sunpm_tag(
                        name,
                        equipment_type=eq_type,
                        knowledge=knowledge,
                        get_active_knowledge_fn=get_active_knowledge,
                    )
                )
                if (
                    inferred
                    and validate_tag_metrology(
                        inferred, unit=unit, dtype=dtype, fc=fc, action=action, name=name
                    ).is_valid
                ):
                    issues.append(
                        DefinitionAuditIssue(
                            line=line_num,
                            severity="INFO",
                            code="UNTAGGED_VARIABLE",
                            field="Tag",
                            message=f"Line {line_num}: Untagged variable '{name}' matches SunPM tag '{inferred}'.",
                            suggestion=inferred,
                        )
                    )

            if tag:
                met = validate_tag_metrology(
                    tag,
                    unit=unit,
                    dtype=dtype,
                    fc=fc,
                    action=action,
                    name=name,
                )
                if not met.is_valid:
                    severity = (
                        "ERROR"
                        if (met.code == "INCOHERENT_ACTION" and strict_actions)
                        else "WARNING"
                    )
                    issues.append(
                        DefinitionAuditIssue(
                            line=line_num,
                            severity=severity,
                            code=met.code,
                            field=met.field,
                            message=f"Line {line_num}: {met.message}",
                            suggestion=met.suggestion,
                        )
                    )

    except ValueError as e:
        issues.append(
            DefinitionAuditIssue(
                line=0,
                severity="ERROR",
                code="ENCODING_ERROR",
                field="file",
                message=str(e),
            )
        )
    except Exception as e:
        issues.append(
            DefinitionAuditIssue(
                line=0,
                severity="ERROR",
                code="READ_ERROR",
                field="file",
                message=f"Error reading definition file: {e}",
            )
        )

    errs = sum(1 for i in issues if i.severity == "ERROR")
    warns = sum(1 for i in issues if i.severity == "WARNING")
    infos = sum(1 for i in issues if i.severity == "INFO")

    return DefinitionAuditReport(
        filepath=str(p),
        is_valid=errs == 0,
        register_count=total_registers,
        issues=issues,
        stats={"errors": errs, "warnings": warns, "infos": infos, "registers": total_registers},
    )


def audit_definitions_directory(
    directory: str | Path,
    strict_overlap: bool = False,
    strict_actions: bool = False,
    knowledge: DatasetKnowledge | None = None,
    *,
    infer_fn: Callable[..., str] | None = None,
) -> dict[str, DefinitionAuditReport]:
    """Batch audit all WebdynSunPM definition files inside a directory."""
    d_path = Path(directory)
    reports: dict[str, DefinitionAuditReport] = {}
    if not d_path.is_dir():
        return reports

    snapshot = knowledge if knowledge is not None else get_active_knowledge()
    infer_cb = infer_fn or infer_sunpm_tag

    @lru_cache(maxsize=16384)
    def infer(name: str, equipment: str) -> str:
        return infer_cb(
            name,
            equipment_type=equipment,
            knowledge=snapshot,
        )

    for csv_file in iter_definition_csvs(d_path):
        reports[str(csv_file)] = audit_definition_file(
            csv_file,
            strict_overlap=strict_overlap,
            strict_actions=strict_actions,
            knowledge=knowledge,
            _infer=infer,
        )

    return reports


def auto_fix_definition_file(
    input_path: str | Path,
    output_path: str | Path | None = None,
    auto_tag: bool = True,
    normalize_legacy: bool = True,
    deduplicate: bool = True,
    *,
    infer_fn: Callable[..., str] | None = None,
) -> dict[str, int]:
    """Auto-repair legacy tags, missing canonical tags, and duplicate rows."""
    infer_cb = infer_fn or infer_sunpm_tag
    in_p = Path(input_path)
    out_p = Path(output_path) if output_path else in_p

    lines = _read_definition_csv_rows(in_p)
    if not lines:
        return {"tags_normalized": 0, "tags_inferred": 0, "duplicates_removed": 0}

    header = lines[0]
    detected_type = header[1].strip() if len(header) > 1 else "Inverter"

    counts = {"tags_normalized": 0, "tags_inferred": 0, "duplicates_removed": 0}
    new_lines: list[list[str]] = [header]
    seen_rows: set[tuple[str, str, str, str]] = set()
    seen_tags: set[str] = set()
    untagged_rows: list[list[str]] = []

    for row in lines[1:]:
        if len(row) < 7:
            new_lines.append(list(row))
            continue

        row_copy = list(row)
        fc = row_copy[1].strip() if len(row_copy) > 1 else ""
        addr = row_copy[2].strip() if len(row_copy) > 2 else ""
        dtype = row_copy[3].strip().upper() if len(row_copy) > 3 else ""
        var_name = row_copy[5].strip() if len(row_copy) > 5 else ""
        existing_tag = row_copy[6].strip()

        row_key = (fc, addr, dtype, var_name)
        if deduplicate and row_key in seen_rows:
            counts["duplicates_removed"] += 1
            continue
        seen_rows.add(row_key)

        if existing_tag:
            norm = normalize_tag_to_sunpm(existing_tag) if normalize_legacy else existing_tag
            if norm and norm not in seen_tags:
                row_copy[6] = norm
                seen_tags.add(norm)
                if norm != existing_tag:
                    counts["tags_normalized"] += 1
            elif (not normalize_legacy or norm == existing_tag) and existing_tag not in seen_tags:
                row_copy[6] = existing_tag
                seen_tags.add(existing_tag)
            else:
                row_copy[6] = ""
                if normalize_legacy and norm != existing_tag:
                    counts["tags_normalized"] += 1
        else:
            untagged_rows.append(row_copy)

        new_lines.append(row_copy)

    if auto_tag:
        for row_copy in untagged_rows:
            fc = row_copy[1].strip() if len(row_copy) > 1 else ""
            dtype = row_copy[3].strip() if len(row_copy) > 3 else ""
            var_name = row_copy[5].strip() if len(row_copy) > 5 else ""
            unit = row_copy[9].strip() if len(row_copy) > 9 else ""
            action = row_copy[10].strip() if len(row_copy) > 10 else ""
            inferred = infer_cb(
                variable_name=var_name,
                existing_tag="",
                equipment_type=detected_type,
                normalize_existing=normalize_legacy,
            )
            if inferred.startswith("CMD_") and not (fc in {"1", "3"} and action in {"0", "1"}):
                inferred = ""
            if (
                inferred
                and not validate_tag_metrology(
                    inferred, unit=unit, dtype=dtype, fc=fc, action=action, name=var_name
                ).is_valid
            ):
                inferred = ""
            if inferred and inferred not in seen_tags:
                row_copy[6] = inferred
                seen_tags.add(inferred)
                counts["tags_inferred"] += 1

    for seq_idx, row in enumerate(new_lines[1:], start=1):
        if row:
            row[0] = str(seq_idx)

    with staged_text_output(str(out_p)) as out_f:
        writer = csv.writer(out_f, delimiter=";", lineterminator="\r\n")
        writer.writerows(new_lines)

    return counts
