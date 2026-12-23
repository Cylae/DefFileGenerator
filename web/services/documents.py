#!/usr/bin/env python3
"""Web Studio synchronous document conversion, validation, tagging, and audit helpers."""

from __future__ import annotations

import logging
import math
import os
import re
import sys
from itertools import islice
from typing import Any

from fastapi import HTTPException

from DefFileGenerator.def_gen import (
    Generator,
    GeneratorConfig,
    ValidationReport,
    peek_generator,
    run_generator,
)
from DefFileGenerator.extractor import Extractor
from DefFileGenerator.io_utils import definition_preview
from web.middleware import MAX_WEB_REGISTERS
from web.sunspec import _read_sunspec_output

logger = logging.getLogger("DefFileGenerator.web")


def _convert_document(
    input_path: str,
    output_path: str,
    ext: str,
    safe_filename: str,
    manufacturer: str,
    model: str,
    protocol: str,
    category: str,
    address_offset: int,
    forced_write: str,
    tag: bool = True,
    sunspec_mode: str = "auto",
    sunspec_base: int = 40000,
    sunspec_ports: int = 0,
    *,
    extractor_cls: Any = None,
    generator_cls: Any = None,
    run_generator_fn: Any = None,
) -> dict[str, Any]:
    """Process the complete document outside the request event loop."""
    ext_cls = Extractor if extractor_cls is None else extractor_cls
    gen_cls = Generator if generator_cls is None else generator_cls
    run_gen_fn = run_generator if run_generator_fn is None else run_generator_fn
    protocol = gen_cls.normalize_protocol(protocol)
    extractor = ext_cls()
    try:
        if ext in [".xlsx", ".xlsm", ".xltx", ".xltm"]:
            raw_data = extractor.extract_from_excel(input_path)
        elif ext == ".pdf":
            raw_data = extractor.extract_from_pdf(input_path)
        elif ext in {".csv", ".tsv", ".txt"}:
            raw_data = extractor.extract_from_csv(input_path)
        elif ext == ".xml":
            raw_data = extractor.extract_from_xml(input_path)
        elif ext == ".json":
            raw_data = extractor.extract_from_json(input_path)
        else:
            raise HTTPException(status_code=400, detail=f"Unsupported file format '{ext}'.")
    except HTTPException:
        raise
    except Exception:
        logger.exception("Extraction error for %s", safe_filename)
        raise HTTPException(
            status_code=400,
            detail="Failed to extract registers from uploaded file.",
        ) from None

    try:
        has_data, raw_data_peeked = peek_generator(raw_data)
        if not has_data:
            raise HTTPException(
                status_code=400,
                detail="No readable register tables found in uploaded file.",
            )

        mapped_gen = extractor.map_and_clean(raw_data_peeked, address_offset)
        has_regs, mapped_peeked = peek_generator(mapped_gen)
        if not has_regs:
            raise HTTPException(
                status_code=400,
                detail="No valid registers mapped after field cleaning step.",
            )

        max_regs = int(getattr(sys.modules.get("web.app"), "MAX_WEB_REGISTERS", MAX_WEB_REGISTERS))
        full_mapped = list(islice(mapped_peeked, max_regs + 1))
        if len(full_mapped) > max_regs:
            raise HTTPException(
                status_code=400,
                detail=f"Uploaded file contains more than {max_regs} registers, exceeding the maximum allowable limit of {max_regs}.",
            )

        # Studio previews supported rows and reports the exclusions alongside the result.
        excluded = []
        supported = []
        for line, row in enumerate(full_mapped, 2):
            dtype = gen_cls.normalize_type(row.get("Type") or "")
            if gen_cls.validate_type(dtype):
                supported.append(row)
            else:
                excluded.append(
                    dict(
                        line=line,
                        severity="WARNING",
                        code="INVALID_TYPE",
                        field="Type",
                        message=f"Skipped unsupported type {dtype}",
                    )
                )
        config = GeneratorConfig(
            input_file=input_path,
            output=output_path,
            manufacturer=manufacturer,
            model=model,
            protocol=protocol,
            category=category,
            forced_write=forced_write,
            address_offset=0,
            strict_validation=True,
        )
        if not supported or run_gen_fn(config, input_data=supported) is False:
            raise HTTPException(
                status_code=400,
                detail="Core generator processing failed for uploaded file.",
            )
    except HTTPException:
        raise
    except Exception:
        logger.exception("Core engine processing failed for %s", safe_filename)
        raise HTTPException(
            status_code=400,
            detail="Core generator processing failed for uploaded file.",
        ) from None

    if not os.path.exists(output_path):
        raise HTTPException(status_code=500, detail="Failed to generate output CSV definition.")

    if tag:
        try:
            from DefFileGenerator.knowledge_miner import enrich_definition_file

            enrich_definition_file(output_path, output_path, equipment_type=category)
        except Exception:
            logger.exception("Auto-tagging failed for %s", safe_filename)
            raise HTTPException(400, "Failed to enrich definition with canonical tags.") from None

    try:
        report = Generator().validate_csv_detailed(output_path, strict=True)
        if not report.is_valid:
            error_items = [
                f"Line {iss.line} [{iss.field or 'syntax'}]: {iss.message}"
                for iss in report.issues
                if iss.severity == "ERROR"
            ]
            sample = " | ".join(error_items[:5])
            if len(error_items) > 5:
                sample += f" (+{len(error_items) - 5} more)"
            raise HTTPException(
                status_code=400,
                detail=f"Generated definition failed strict validation: {sample}",
            )
        with open(output_path, encoding="utf-8-sig", newline="") as generated:
            csv_content = generated.read()
    except HTTPException:
        raise
    except Exception:
        logger.exception("Validation check encountered an error on generated CSV")
        raise HTTPException(
            status_code=400, detail="Failed to validate generated definition CSV."
        ) from None

    preview_rows = definition_preview(csv_content, limit=500)

    mfg_clean = "".join(
        c for c in manufacturer.lower().replace(" ", "_") if c.isalnum() or c == "_"
    )[:50]
    filename_mfg = mfg_clean or "manufacturer"
    model_clean = "".join(c for c in model.lower().replace(" ", "_") if c.isalnum() or c == "_")[
        :50
    ]
    filename_model = model_clean or "model"
    out_filename = f"{filename_mfg}_{filename_model}_definition.csv"

    sunspec_files: list[dict[str, Any]] = []
    sunspec_reason = None
    if sunspec_mode != "off":
        try:
            from DefFileGenerator.sunspec import (
                SunSpecCliMode,
                SunSpecDefinitionGenerator,
                SunSpecRelevanceEvaluator,
            )

            evaluator = SunSpecRelevanceEvaluator()
            mode_enum = SunSpecCliMode(sunspec_mode)
            decision = evaluator.evaluate(
                source_path=input_path,
                raw_text=None,
                intermediate_rows=full_mapped,
                cli_mode=mode_enum,
                manufacturer=manufacturer,
                model=model,
                category=category,
                forced_base_address=sunspec_base,
                forced_ports=sunspec_ports if sunspec_ports > 0 else None,
            )
            sunspec_reason = decision.reason
            if decision.should_generate and not decision.targets:
                raise HTTPException(400, "SunSpec evaluation produced no targets.")
            if decision.should_generate:
                generator = SunSpecDefinitionGenerator()
                out_dir = os.path.dirname(output_path)
                for tgt in decision.targets:
                    gen_res = generator.generate(
                        target=tgt,
                        output_dir=out_dir,
                        pics_doc=decision.pics_doc,
                        force_overwrite=True,
                    )
                    s_content = _read_sunspec_output(gen_res)
                    s_preview = definition_preview(s_content, limit=200)
                    sunspec_files.append(
                        {
                            "filename": gen_res.output_path.name,
                            "register_count": gen_res.register_count,
                            "is_valid": gen_res.is_valid,
                            "preview": s_preview,
                            "csv_content": s_content,
                            "profile": tgt.profile.value,
                            "topology": tgt.topology.value,
                        }
                    )
        except HTTPException:
            raise
        except Exception:
            logger.exception("SunSpec evaluation or generation failed for %s", safe_filename)
            raise HTTPException(400, "SunSpec evaluation or generation failed.") from None

    return {
        "success": True,
        "is_valid": report.is_valid,
        "filename": out_filename,
        "register_count": report.register_count,
        "extracted_count": len(full_mapped),
        "preview": preview_rows,
        "csv_content": csv_content,
        "issues": excluded + _serialize_issues(report),
        "stats": report.stats,
        "sunspec_generated": len(sunspec_files) > 0,
        "sunspec_files": sunspec_files,
        "sunspec_reason": sunspec_reason,
    }


def _serialize_issues(report: ValidationReport) -> list[dict[str, Any]]:
    return [
        {
            "line": issue.line,
            "severity": issue.severity,
            "code": issue.code,
            "field": issue.field,
            "message": issue.message,
        }
        for issue in report.issues[:1000]
    ]


def _validate_document(
    input_path: str, safe_filename: str, *, generator_cls: Any = None
) -> dict[str, Any]:
    gen_cls = Generator if generator_cls is None else generator_cls
    try:
        report = gen_cls().validate_csv_detailed(input_path, strict=True)
    except Exception:
        logger.exception("Validation error for %s", safe_filename)
        raise HTTPException(
            status_code=400, detail="Failed to validate uploaded definition CSV."
        ) from None
    return {
        "filename": safe_filename,
        "valid": report.is_valid,
        "register_count": report.register_count,
        "issues": _serialize_issues(report),
        "stats": report.stats,
    }


def _tag_document(
    input_path: str,
    output_path: str,
    safe_filename: str,
    category: str,
    overwrite: bool,
    normalize_legacy: bool,
) -> dict[str, Any]:
    from DefFileGenerator.knowledge_miner import enrich_definition_file

    try:
        count = enrich_definition_file(
            input_path=input_path,
            output_path=output_path,
            equipment_type=category,
            overwrite_existing=overwrite,
            normalize_legacy=normalize_legacy,
        )
        report = Generator().validate_csv_detailed(output_path, strict=False)
        with open(output_path, encoding="utf-8-sig", newline="") as f:
            csv_content = f.read()
    except Exception:
        logger.exception("Tagging error for %s", safe_filename)
        raise HTTPException(
            status_code=400, detail="Failed to enrich definition file with SunPM tags."
        ) from None

    preview_rows = definition_preview(csv_content, limit=500)
    return {
        "success": True,
        "filename": safe_filename,
        "tags_updated": count,
        "updated_count": count,
        "register_count": report.register_count,
        "total_registers": report.register_count,
        "preview": preview_rows,
        "csv_content": csv_content,
        "stats": report.stats,
    }


def _audit_document(
    input_path: str,
    output_path: str,
    safe_filename: str,
    strict_overlap: bool,
    auto_fix: bool,
) -> dict[str, Any]:
    from dataclasses import asdict

    from DefFileGenerator.knowledge_miner import (
        audit_definition_file,
        auto_fix_definition_file,
    )

    fix_stats = None
    target_path = input_path
    try:
        if auto_fix:
            fix_stats = auto_fix_definition_file(input_path, output_path=output_path)
            target_path = output_path
        report = audit_definition_file(target_path, strict_overlap=strict_overlap)
    except Exception:
        logger.exception("Audit error for %s", safe_filename)
        raise HTTPException(status_code=400, detail="Failed to audit definition file.") from None

    errors_list = [asdict(e) for e in report.errors]
    warnings_list = [asdict(w) for w in report.warnings]
    infos_list = [asdict(i) for i in report.infos]

    issues_list: list[dict[str, Any]] = []
    for item in errors_list:
        entry = dict(item)
        entry["level"] = "error"
        issues_list.append(entry)
    for item in warnings_list:
        entry = dict(item)
        entry["level"] = "warning"
        issues_list.append(entry)
    for item in infos_list:
        entry = dict(item)
        entry["level"] = "info"
        issues_list.append(entry)

    result: dict[str, Any] = {
        "success": True,
        "filename": safe_filename,
        "valid": report.is_valid,
        "is_valid": report.is_valid,
        "register_count": report.register_count,
        "stats": report.stats,
        "error_count": len(errors_list),
        "warning_count": len(warnings_list),
        "info_count": len(infos_list),
        "errors": errors_list,
        "warnings": warnings_list,
        "infos": infos_list,
        "issues": issues_list,
    }

    try:
        from pathlib import Path

        from DefFileGenerator.production_governor import verify_file_pillars

        pillars_valid, pillar_issues = verify_file_pillars(Path(target_path))
        result["pillars_valid"] = pillars_valid
        result["pillar_issues"] = pillar_issues
    except Exception as e:
        logger.warning("Pillars check error: %s", e)
        result["pillars_valid"] = False
        result["pillar_issues"] = [str(e)]

    if fix_stats:
        result["fix_applied"] = fix_stats
        with open(target_path, encoding="utf-8-sig", newline="") as f:
            content_fixed = f.read()
            result["csv_content"] = content_fixed
            result["fixed_csv_content"] = content_fixed
    return result


def _sanitize_revalidate_field(val: Any) -> str:
    """Sanitize user-edited definition fields against formula injection and CSV delimiter corruption."""
    if val is None:
        return ""
    if isinstance(val, (int, float)):
        return Generator.sanitize_csv_field(val)
    flat = str(val).replace(";", " ").replace("\r\n", " ").replace("\r", " ").replace("\n", " ")
    sanitized = Generator.sanitize_csv_field(flat)
    return sanitized.replace(";", " ").replace("\r", " ").replace("\n", " ")


def _edit_coefficient(value: str | float, field: str, index: int) -> str:
    try:
        numeric = float(value)
    except (ValueError, OverflowError):
        numeric = math.nan
    if not math.isfinite(numeric):
        raise HTTPException(status_code=400, detail=f"Register {index} requires a finite {field}.")
    if numeric == 0 and re.search(r"[1-9]", str(value).lower().split("e")[0]):
        raise HTTPException(
            status_code=400, detail=f"Register {index} has an out-of-range {field}."
        )
    formatted = f"{numeric:.6f}"
    return formatted if float(formatted) == numeric else str(numeric)
