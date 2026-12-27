#!/usr/bin/env python3
"""Web Studio synchronous document conversion, validation, tagging, and audit helpers."""

from __future__ import annotations

import csv
import io
import logging
import math
import os
import re
import sys
import tempfile
from itertools import islice
from pathlib import Path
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
from web.middleware import MAX_WEB_REGISTERS, _classify_pillar_issues

logger = logging.getLogger("DefFileGenerator.web")


def _read_sunspec_output(result: Any) -> str:
    """Read validated SunSpec CSV output or raise HTTP 400."""
    if not result.is_valid or not result.output_path.is_file():
        raise HTTPException(400, "SunSpec generation produced no valid output.")
    with result.output_path.open(encoding="utf-8-sig", newline="") as stream:
        return str(stream.read())


def _extract_rows_for_extension(
    extractor: Any,
    input_path: str,
    ext: str,
    safe_filename: str,
    *,
    enable_ocr: bool = False,
) -> Any:
    """Dispatch extraction by file extension and map extraction failures to HTTP 400."""
    try:
        if ext in (".xlsx", ".xls", ".xlsm", ".xltx", ".xltm"):
            return extractor.extract_from_excel(input_path)
        if ext == ".pdf":
            if enable_ocr:
                return extractor.extract_from_pdf(input_path, enable_ocr=True)
            return extractor.extract_from_pdf(input_path)
        if ext in {".csv", ".tsv", ".txt"}:
            return extractor.extract_from_csv(input_path)
        if ext == ".xml":
            return extractor.extract_from_xml(input_path)
        if ext == ".json":
            return extractor.extract_from_json(input_path)
        if ext == ".md":
            return extractor.extract_from_markdown(input_path)
        if ext in {".html", ".htm"}:
            return extractor.extract_from_html(input_path)
        if ext == ".docx":
            return extractor.extract_from_docx(input_path)
        if ext in {".yaml", ".yml"}:
            return extractor.extract_from_yaml(input_path)
        raise HTTPException(status_code=400, detail=f"Unsupported file format '{ext}'.")
    except HTTPException:
        raise
    except Exception:
        logger.exception("Extraction error for %s", safe_filename)
        raise HTTPException(
            status_code=400,
            detail="Failed to extract registers from uploaded file.",
        ) from None


def parse_ini_packing_breakdown(ini_text: str) -> dict[str, Any]:
    """Build a structured request-block and gap breakdown from WebdynSun Classic .ini text."""
    _var_type_words = {1: 1, 2: 1, 3: 1, 4: 1, 5: 2, 6: 2, 7: 2, 8: 2}
    requests_list: list[dict[str, Any]] = []
    requests_by_id: dict[int, dict[str, Any]] = {}
    section = ""

    for raw_line in ini_text.splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        if line == "Modbus_RequestsTables={":
            section = "req"
            continue
        if line == "Modbus_VariablesTables={":
            section = "var"
            continue
        if line == "}":
            section = ""
            continue
        cols = line.split(";")
        if section == "req" and len(cols) >= 8 and cols[0].isascii() and cols[0].isdigit():
            try:
                req_idx = int(cols[0])
                fc = int(cols[2])
                write_fc = int(cols[3])
                start_addr = int(cols[4])
                reg_count = max(0, int(cols[5]))
            except ValueError:
                continue
            block: dict[str, Any] = {
                "req_index": req_idx,
                "name": cols[1],
                "fc": fc,
                "write_fc": write_fc,
                "start_addr": start_addr,
                "end_addr": start_addr + max(0, reg_count - 1),
                "reg_count": reg_count,
                "enable_reading": cols[6],
                "enable_writing": cols[7],
                "variables": [],
                "_used_offsets": set(),
            }
            requests_list.append(block)
            requests_by_id[req_idx] = block
        elif section == "var" and len(cols) >= 12 and cols[0].isascii() and cols[0].isdigit():
            try:
                var_idx = int(cols[0])
                req_idx = int(cols[1])
                var_type = int(cols[3])
                pos = int(cols[5])
            except ValueError:
                continue
            target_block = requests_by_id.get(req_idx)
            if target_block is None:
                continue
            rel_offset = max(0, pos - 1)
            if var_type == 9:
                width = max(1, target_block["reg_count"] - rel_offset)
            else:
                width = _var_type_words.get(var_type, 1)
            for off in range(rel_offset, min(target_block["reg_count"], rel_offset + width)):
                target_block["_used_offsets"].add(off)
            target_block["variables"].append(
                {
                    "var_index": var_idx,
                    "name": cols[2],
                    "var_type": var_type,
                    "pos": pos,
                    "reg_count": width,
                    "unit": cols[10],
                    "action": cols[11],
                }
            )

    total_words = 0
    total_used = 0
    read_requests = 0
    write_requests = 0
    var_count = 0
    serialized_blocks: list[dict[str, Any]] = []
    for idx, block in enumerate(requests_list):
        reg_count = block["reg_count"]
        used_offsets: set[int] = block.pop("_used_offsets")
        used_words = len(used_offsets)

        total_words += reg_count
        total_used += used_words
        var_count += len(block["variables"])
        if block["write_fc"]:
            write_requests += 1
        else:
            read_requests += 1

        if idx >= 250:
            continue

        gap_words = max(0, reg_count - used_words)
        eff = round(100.0 * used_words / reg_count, 1) if reg_count > 0 else 100.0

        gaps: list[dict[str, int]] = []
        gap_start: int | None = None
        for off in range(reg_count):
            if off not in used_offsets:
                if gap_start is None:
                    gap_start = off
            elif gap_start is not None:
                gaps.append(
                    {
                        "start_addr": block["start_addr"] + gap_start,
                        "offset": gap_start,
                        "count": off - gap_start,
                    }
                )
                gap_start = None
        if gap_start is not None:
            gaps.append(
                {
                    "start_addr": block["start_addr"] + gap_start,
                    "offset": gap_start,
                    "count": reg_count - gap_start,
                }
            )

        block["used_words"] = used_words
        block["gap_words"] = gap_words
        block["efficiency_pct"] = min(100.0, eff)
        block["gaps"] = gaps
        block["variables"] = block["variables"][:100]
        serialized_blocks.append(block)

    overall_eff = (
        min(100.0, round(100.0 * total_used / total_words, 1)) if total_words > 0 else 100.0
    )
    return {
        "request_count": len(requests_list),
        "read_requests": read_requests,
        "write_requests": write_requests,
        "variable_count": var_count,
        "total_words_polled": total_words,
        "used_words": total_used,
        "gap_words": max(0, total_words - total_used),
        "packing_efficiency_pct": overall_eff,
        "blocks": serialized_blocks,
    }


def compute_ini_packing_breakdown_from_csv(csv_text: str) -> dict[str, Any] | None:
    """Compute Classic .ini request-packing breakdown directly from WebdynSunPM CSV text."""
    from DefFileGenerator.webdynsun_ini import render_webdynsun_ini_from_rows

    rows = [
        r
        for r in csv.reader(io.StringIO(csv_text.lstrip("\ufeff"), newline=""), delimiter=";")
        if r and any(cell.strip() for cell in r)
    ]
    if len(rows) < 2:
        return None
    data_rows = [r for r in rows[1:] if len(r) == 11]
    if not data_rows:
        return None
    try:
        ini_text, skipped = render_webdynsun_ini_from_rows(
            data_rows, split_64bit=False, max_gap=4, max_read_regs=64
        )
    except ValueError:
        return None
    breakdown = parse_ini_packing_breakdown(ini_text)
    breakdown["skipped_count"] = len(skipped)
    return breakdown


def _run_optional_sunspec_conversion(
    input_path: str,
    full_mapped: list[dict[str, Any]],
    sunspec_mode: str,
    manufacturer: str,
    model: str,
    category: str,
    sunspec_base: int,
    sunspec_ports: int,
    safe_filename: str,
    *,
    output_dir: str,
) -> tuple[list[dict[str, Any]], str | None]:
    """Run optional SunSpec evaluation and definition generation when enabled."""
    if sunspec_mode == "off":
        return [], None
    sunspec_files: list[dict[str, Any]] = []
    sunspec_reason: str | None = None
    try:
        from DefFileGenerator.sunspec import (
            SunSpecCliMode,
            SunSpecDefinitionGenerator,
            SunSpecRelevanceEvaluator,
        )

        evaluator = SunSpecRelevanceEvaluator()
        decision = evaluator.evaluate(
            source_path=input_path,
            raw_text=None,
            intermediate_rows=full_mapped,
            cli_mode=SunSpecCliMode(sunspec_mode),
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
            for tgt in decision.targets:
                gen_res = generator.generate(
                    target=tgt,
                    output_dir=output_dir,
                    pics_doc=decision.pics_doc,
                    force_overwrite=True,
                )
                s_content = _read_sunspec_output(gen_res)
                sunspec_files.append(
                    {
                        "filename": gen_res.output_path.name,
                        "register_count": gen_res.register_count,
                        "is_valid": gen_res.is_valid,
                        "preview": definition_preview(s_content, limit=200),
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
    return sunspec_files, sunspec_reason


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
    address_convention: str = "none",
    byte_order: str | None = None,
    sort_registers: bool = False,
    deduplicate_policy: str = "warn",
    canonicalize_units: bool = False,
    extract_units_from_name: bool = False,
    emit_classic_ini: bool = False,
    verify_loopback: bool = False,
    enable_ocr: bool = False,
    export_targets: tuple[str, ...] | list[str] = (),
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
    raw_data = _extract_rows_for_extension(
        extractor, input_path, ext, safe_filename, enable_ocr=enable_ocr
    )

    try:
        has_data, raw_data_peeked = peek_generator(raw_data)
        if not has_data:
            raise HTTPException(
                status_code=400,
                detail="No readable register tables found in uploaded file.",
            )

        mapped_gen = extractor.map_and_clean(
            raw_data_peeked, 0, canonical_tags=tag, address_convention=address_convention
        )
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
        explicit_input_tags: set[str] = set()
        for line, row in enumerate(full_mapped, 2):
            dtype = gen_cls.normalize_type(row.get("Type") or "")
            if gen_cls.validate_type(dtype):
                raw_t = str(row.get("Tag") or row.get("tag") or "").strip()
                if raw_t:
                    explicit_input_tags.add(raw_t)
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
            address_offset=address_offset,
            strict_validation=True,
            address_convention=address_convention,
            byte_order=byte_order,
            sort_registers=sort_registers,
            deduplicate_policy=deduplicate_policy,
            canonicalize_units=canonicalize_units,
            extract_units_from_name=extract_units_from_name,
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
            from DefFileGenerator.io_utils import staged_text_output
            from DefFileGenerator.knowledge_miner import enrich_definition_file

            fallback_slugs: dict[int, str] = {}
            stage_rows = list(
                csv.reader(
                    io.StringIO(
                        Path(output_path).read_bytes().decode("utf-8-sig"),
                        newline="",
                    ),
                    delimiter=";",
                )
            )
            cleared_any = False
            for r_idx in range(1, len(stage_rows)):
                row_cells = stage_rows[r_idx]
                if len(row_cells) < 7:
                    continue
                cur_tag = row_cells[6].strip()
                if cur_tag and cur_tag not in explicit_input_tags:
                    fallback_slugs[r_idx] = cur_tag
                    row_cells[6] = ""
                    cleared_any = True
            if cleared_any:
                with staged_text_output(output_path, encoding="utf-8") as fp:
                    csv.writer(fp, delimiter=";", lineterminator="\r\n").writerows(stage_rows)

            enrich_definition_file(output_path, output_path, equipment_type=category)

            if fallback_slugs:
                enriched_rows = list(
                    csv.reader(
                        io.StringIO(
                            Path(output_path).read_bytes().decode("utf-8-sig"),
                            newline="",
                        ),
                        delimiter=";",
                    )
                )
                used_tags = {r[6].strip() for r in enriched_rows[1:] if len(r) > 6 and r[6].strip()}
                restored_any = False
                for r_idx, slug in fallback_slugs.items():
                    if r_idx < len(enriched_rows) and len(enriched_rows[r_idx]) > 6:
                        if not enriched_rows[r_idx][6].strip() and slug not in used_tags:
                            enriched_rows[r_idx][6] = slug
                            used_tags.add(slug)
                            restored_any = True
                if restored_any:
                    with staged_text_output(output_path, encoding="utf-8") as fp:
                        csv.writer(fp, delimiter=";", lineterminator="\r\n").writerows(
                            enriched_rows
                        )
        except Exception:
            logger.exception("Auto-tagging failed for %s", safe_filename)
            raise HTTPException(400, "Failed to enrich definition with canonical tags.") from None

    try:
        report = gen_cls().validate_csv_detailed(output_path, strict=True)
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

    sunspec_files, sunspec_reason = _run_optional_sunspec_conversion(
        input_path=input_path,
        full_mapped=full_mapped,
        sunspec_mode=sunspec_mode,
        manufacturer=manufacturer,
        model=model,
        category=category,
        sunspec_base=sunspec_base,
        sunspec_ports=sunspec_ports,
        safe_filename=safe_filename,
        output_dir=os.path.dirname(output_path),
    )

    ini_content: str | None = None
    ini_filename: str | None = None
    ini_stats: dict[str, Any] | None = None
    packing_breakdown: dict[str, Any] | None = None
    ini_path: Path | None = None
    if emit_classic_ini:
        from DefFileGenerator.core.compiler import _UNREPRESENTABLE_CLASSIC_SWAPS
        from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

        ini_path = Path(os.path.dirname(output_path)) / "generated_definition.ini"
        ini_stats = {}
        try:
            try:
                convert_sunpm_csv_to_webdynsun_ini(
                    Path(output_path), ini_path, split_64bit=True, optimize=True, stats=ini_stats
                )
            except ValueError as exc:
                parsed_csv = list(
                    csv.reader(
                        io.StringIO(csv_content.lstrip("\ufeff"), newline=""),
                        delimiter=";",
                    )
                )
                has_bad_endian = any(
                    len(r) > 3 and r[3].strip().upper() in _UNREPRESENTABLE_CLASSIC_SWAPS
                    for r in parsed_csv[1:]
                )
                if has_bad_endian:
                    raise ValueError(
                        "Classic INI cannot represent non-native 16/32-bit byte swaps without data corruption"
                    ) from exc
                ini_stats = {}
                convert_sunpm_csv_to_webdynsun_ini(
                    Path(output_path),
                    ini_path,
                    split_64bit=False,
                    optimize=True,
                    stats=ini_stats,
                )
            ini_content = ini_path.read_bytes().decode("utf-8")
            ini_filename = out_filename.replace(".csv", ".ini")
            packing_breakdown = parse_ini_packing_breakdown(ini_content)
        except (OSError, ValueError) as exc:
            raise HTTPException(
                status_code=400, detail=f"Classic INI generation failed: {exc}"
            ) from None

    loopback: dict[str, Any] | None = None
    if verify_loopback:
        from DefFileGenerator.virtual_lab.modbus_sim import verify_definition_loopback

        try:
            loopback = verify_definition_loopback(Path(output_path), ini_path)
        except (OSError, ValueError, RuntimeError) as exc:
            raise HTTPException(
                status_code=400, detail=f"Virtual Modbus loopback verification failed: {exc}"
            ) from None

    from DefFileGenerator.core.compiler import compute_quality_scorecard

    scorecard_obj = compute_quality_scorecard(
        csv_content, report, ini_stats=ini_stats, loopback=loopback
    )
    scorecard = scorecard_obj.to_dict()

    exported_targets_payload: dict[str, list[dict[str, Any]]] = {}
    if export_targets:
        from DefFileGenerator.core.backends.base import BackendContext, BackendRegistry
        from DefFileGenerator.core.ir import ir_from_csv_text

        registry = BackendRegistry.default()
        try:
            resolved_targets = tuple(registry.resolve_name(t) for t in export_targets)
            ir_model = ir_from_csv_text(
                csv_content,
                scorecard=scorecard,
                address_convention="none",
                address_convention_provenance=address_convention,  # type: ignore[arg-type]
            )
            ctx = BackendContext(
                csv_content=csv_content,
                ini_content=ini_content,
                ini_stats=ini_stats,
                scorecard=scorecard_obj,
                filename_stem=Path(out_filename).stem,
            )
            exported = registry.export_many(ir_model, resolved_targets, context=ctx)
            for t_name, b_res in exported.items():
                artifacts_out: list[dict[str, Any]] = []
                for art in b_res.artifacts:
                    if isinstance(art.content, bytes):
                        artifacts_out.append(
                            {
                                "filename": art.filename,
                                "media_type": art.media_type,
                                "encoding": "base64",
                                "size_bytes": len(art.content),
                                "is_binary": True,
                            }
                        )
                    else:
                        artifacts_out.append(
                            {
                                "filename": art.filename,
                                "media_type": art.media_type,
                                "content": art.content,
                                "is_binary": False,
                            }
                        )
                exported_targets_payload[t_name] = artifacts_out
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=f"Export target error: {exc}") from None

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
        "scorecard": scorecard,
        "ini_content": ini_content,
        "ini_filename": ini_filename,
        "ini_stats": ini_stats,
        "packing_breakdown": packing_breakdown,
        "loopback": loopback,
        "exported_targets": exported_targets_payload,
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
        result["pillar_issues"] = ["Pillar verification failed for uploaded definition."]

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


def _revalidate_document(
    safe_filename: str,
    forced_write: str,
    protocol: str,
    category: str,
    manufacturer: str,
    model: str,
    registers: list[Any],
    auto_tag: bool,
    *,
    generator_cls: Any = Generator,
) -> dict[str, Any]:
    """Serialize edited registers, run optional auto-tagging, and revalidate against 5 Pillars."""
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=";", lineterminator="\r\n")
    writer.writerow(
        [
            _sanitize_revalidate_field(protocol),
            _sanitize_revalidate_field(category),
            _sanitize_revalidate_field(manufacturer),
            _sanitize_revalidate_field(model),
            _sanitize_revalidate_field(forced_write),
            "",
            "",
            "",
            "",
            "",
            "",
        ]
    )

    for idx, reg in enumerate(registers, start=1):
        writer.writerow(
            [
                idx,
                _sanitize_revalidate_field(reg.reg_type),
                _sanitize_revalidate_field(reg.address),
                _sanitize_revalidate_field(reg.data_type),
                _sanitize_revalidate_field(reg.operation),
                _sanitize_revalidate_field(reg.name),
                _sanitize_revalidate_field(reg.tag),
                _edit_coefficient(reg.factor, "factor", idx),
                _edit_coefficient(reg.offset, "offset", idx),
                Generator.sanitize_unit(
                    str(reg.unit or "")
                    .replace(";", " ")
                    .replace("\r\n", " ")
                    .replace("\r", " ")
                    .replace("\n", " ")
                ),
                _sanitize_revalidate_field(reg.action),
            ]
        )

    csv_content = buf.getvalue()

    with tempfile.TemporaryDirectory() as temp_dir:
        temp_dir_real = os.path.realpath(temp_dir)
        temp_file_real = os.path.realpath(os.path.join(temp_dir_real, safe_filename))
        if os.path.commonpath([temp_dir_real, temp_file_real]) != temp_dir_real:
            raise HTTPException(status_code=400, detail="Invalid filename provided.")

        with open(temp_file_real, "wb") as f:
            f.write(csv_content.encode("utf-8"))

        if auto_tag:
            try:
                from DefFileGenerator.knowledge_miner import enrich_definition_file

                enrich_definition_file(temp_file_real, temp_file_real, equipment_type=category)
                with open(temp_file_real, encoding="utf-8-sig", newline="") as f:
                    csv_content = f.read()
            except Exception:
                logger.exception("Auto-tagging during revalidation failed")
                raise HTTPException(
                    400, "Failed to enrich definition with canonical tags."
                ) from None

        from DefFileGenerator.core.compiler import compute_quality_scorecard
        from DefFileGenerator.production_governor import verify_file_pillars

        pillars_valid, pillar_issues = verify_file_pillars(Path(temp_file_real), strict_crlf=True)
        report = generator_cls().validate_csv_detailed(
            temp_file_real, strict=True, strict_overlap=True
        )
        preview_rows = definition_preview(csv_content, limit=500)
        pillars_status = _classify_pillar_issues(pillar_issues)
        packing_breakdown = compute_ini_packing_breakdown_from_csv(csv_content)
        scorecard = compute_quality_scorecard(
            csv_content, report, ini_stats=packing_breakdown
        ).to_dict()

        return {
            "success": True,
            "is_valid": pillars_valid and report.is_valid,
            "filename": safe_filename,
            "register_count": report.register_count,
            "issues": pillar_issues
            + [iss.message for iss in report.issues if iss.severity == "ERROR"],
            "pillars": pillars_status,
            "csv_content": csv_content,
            "preview": preview_rows,
            "scorecard": scorecard,
            "packing_breakdown": packing_breakdown,
        }
