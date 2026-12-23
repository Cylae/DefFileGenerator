"""Definition CSV enrichment, semantic audit, and auto-correction engine."""

from __future__ import annotations

import csv
import io
from collections.abc import Callable
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path
from typing import Any

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import iter_definition_csvs, staged_text_output

from .rules import infer_sunpm_tag
from .tags import (
    SUNPM_CANONICAL_TAGS,
    SUNPM_LEGACY_TO_CANONICAL,
    DatasetKnowledge,
    normalize_tag_to_sunpm,
)
from .trainer import get_active_knowledge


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
    raw_bytes = path.read_bytes()
    csv_encoding = "utf-8-sig"
    if raw_bytes.startswith((b"\xff\xfe", b"\xfe\xff")):
        csv_encoding = "utf-16"
    else:
        try:
            raw_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            csv_encoding = "windows-1252"

    text = raw_bytes.decode(csv_encoding, errors="replace")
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
    modified_count = 0
    for row in rows:
        var_name = str(row.get("Name", "") or row.get("Variable", "")).strip()
        existing_tag = str(row.get("Tag", "")).strip()

        if existing_tag and not overwrite_existing:
            if normalize_legacy:
                normalized = normalize_tag_to_sunpm(existing_tag)
                if normalized != existing_tag:
                    row["Tag"] = normalized
                    modified_count += 1
            continue

        inferred = infer_cb(
            variable_name=var_name,
            existing_tag=existing_tag if not overwrite_existing else "",
            equipment_type=equipment_type,
            normalize_existing=normalize_legacy,
        )
        if inferred and inferred != existing_tag:
            row["Tag"] = inferred
            modified_count += 1

    return modified_count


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

    modified = 0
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
                elif existing_tag not in seen_tags:
                    target_tag = existing_tag
                    seen_tags.add(target_tag)
                else:
                    target_tag = ""
            else:
                if existing_tag not in seen_tags:
                    seen_tags.add(existing_tag)
                else:
                    target_tag = ""
            if target_tag != existing_tag:
                row[6] = target_tag
                modified += 1

    for row in rows_out[1:]:
        if len(row) < 7:
            continue
        existing_tag = row[6].strip()
        if existing_tag and not overwrite_existing:
            continue
        fc = row[1].strip() if len(row) > 1 else ""
        action = row[10].strip() if len(row) > 10 else ""
        var_name = row[5].strip() if len(row) > 5 else ""
        inferred = infer_cb(
            variable_name=var_name,
            existing_tag="" if overwrite_existing else existing_tag,
            equipment_type=detected_type,
            normalize_existing=normalize_legacy,
        )
        if inferred.startswith("CMD_") and not (fc in {"1", "3"} and action in {"0", "1"}):
            inferred = ""
        target_tag = ""
        if inferred and inferred not in seen_tags:
            target_tag = inferred
            seen_tags.add(target_tag)
        if target_tag != existing_tag:
            row[6] = target_tag
            modified += 1

    with staged_text_output(str(out_p)) as out_f:
        writer = csv.writer(out_f, delimiter=";", lineterminator="\r\n")
        writer.writerows(rows_out)

    return modified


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

    gen_report = gen.validate_csv_detailed(str(p), strict=False, strict_overlap=strict_overlap)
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
        with open(p, encoding="utf-8-sig", errors="ignore") as f:
            reader = csv.reader(f, delimiter=";")
            header = next(reader, None)
            if not header or len(header) < 2 or not any(header):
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

            eq_type = header[1].strip() if len(header) > 1 else "Inverter"

            for line_num, row in enumerate(reader, start=2):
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
                    elif tag not in SUNPM_CANONICAL_TAGS and not any(
                        tag.startswith(pref)
                        for pref in (
                            "U_DC_MPPT_",
                            "I_DC_MPPT_",
                            "P_DC_MPPT_",
                            "I_DC_STRING_",
                            "U_DC_STRING_",
                        )
                    ):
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
                    if inferred:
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

                u_clean = unit.upper()
                if tag in ("P_AC", "P_AC_1", "P_AC_2", "P_AC_3") and u_clean in (
                    "V",
                    "A",
                    "HZ",
                    "DEG",
                ):
                    issues.append(
                        DefinitionAuditIssue(
                            line=line_num,
                            severity="WARNING",
                            code="INCOHERENT_UNIT",
                            field="Unit",
                            message=f"Line {line_num}: Active power tag '{tag}' has invalid unit '{unit}'.",
                        )
                    )
                if tag in (
                    "U_AC_1",
                    "U_AC_2",
                    "U_AC_3",
                    "U_AC_L1L2",
                    "U_AC_L2L3",
                    "U_AC_L3L1",
                ) and u_clean in ("W", "KW", "A", "HZ"):
                    issues.append(
                        DefinitionAuditIssue(
                            line=line_num,
                            severity="WARNING",
                            code="INCOHERENT_UNIT",
                            field="Unit",
                            message=f"Line {line_num}: AC Voltage tag '{tag}' has invalid unit '{unit}'.",
                        )
                    )
                if tag in ("E_TOT", "E_DAY") and u_clean in ("W", "KW", "V", "A"):
                    issues.append(
                        DefinitionAuditIssue(
                            line=line_num,
                            severity="WARNING",
                            code="INCOHERENT_UNIT",
                            field="Unit",
                            message=f"Line {line_num}: Energy tag '{tag}' has power/voltage unit '{unit}' instead of energy (kWh/Wh).",
                        )
                    )

                if tag.startswith("CMD_") and action == "4":
                    issues.append(
                        DefinitionAuditIssue(
                            line=line_num,
                            severity="ERROR" if strict_actions else "WARNING",
                            code="INCOHERENT_ACTION",
                            field="Action",
                            message=f"Line {line_num}: Remote command '{tag}' has Action=4 (read-only telemetry) instead of 1 (write).",
                            suggestion="1",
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
            elif existing_tag not in seen_tags:
                row_copy[6] = existing_tag
                seen_tags.add(existing_tag)
            else:
                row_copy[6] = ""
        else:
            untagged_rows.append(row_copy)

        new_lines.append(row_copy)

    if auto_tag:
        for row_copy in untagged_rows:
            fc = row_copy[1].strip() if len(row_copy) > 1 else ""
            action = row_copy[10].strip() if len(row_copy) > 10 else ""
            var_name = row_copy[5].strip() if len(row_copy) > 5 else ""
            inferred = infer_cb(
                variable_name=var_name,
                existing_tag="",
                equipment_type=detected_type,
                normalize_existing=normalize_legacy,
            )
            if inferred.startswith("CMD_") and not (fc in {"1", "3"} and action in {"0", "1"}):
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
