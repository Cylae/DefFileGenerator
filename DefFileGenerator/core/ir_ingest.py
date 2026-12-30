"""Build IR models from extracted rows and WebdynSunPM CSV text."""

from __future__ import annotations

import csv
import io
import math
from collections import defaultdict, deque
from collections.abc import Iterable, Mapping
from typing import Any

from DefFileGenerator.core.ir_models import IRModel, IRRegister, SourceFact, TagAttribution
from DefFileGenerator.core.ir_parse import (
    _extract_endianness_and_base_type,
    _infer_action_and_role,
    _parse_address_parts,
    _pick_field,
)
from DefFileGenerator.core.ir_types import (
    FC_TO_SPACE,
    IR_SCHEMA_VERSION,
    AddressConvention,
    IRDisposition,
    IREndianness,
)
from DefFileGenerator.core.protocol_intel import (
    VALID_ADDRESS_CONVENTIONS,
    canonicalize_unit,
    extract_embedded_unit,
    parse_scaling_expression,
    resolve_modicon_address_str,
)
from DefFileGenerator.core.sanitization import (
    calculate_coefficients,
    normalize_protocol,
    parse_numeric,
)
from DefFileGenerator.core.types_and_addresses import (
    determine_info1,
    get_register_count,
    normalize_address_val,
    validate_address,
    validate_type,
)


def ir_from_extracted_rows(
    rows: Iterable[Mapping[str, Any]],
    *,
    manufacturer: str = "Manufacturer",
    model: str = "Model",
    category: str = "Inverter",
    protocol: str = "Modbus",
    forced_write: str = "",
    transport: str = "Modbus",
    address_convention: str = "none",
    byte_order: IREndianness | None = None,
    canonicalize_units: bool = True,
    extract_units_from_name: bool = True,
    source_format: str = "extracted",
    document_title: str = "",
    document_sha256: str = "",
) -> IRModel:
    """Build a Canonical IR v3 model from extracted or Webdyn-normalized row dictionaries."""
    if address_convention not in VALID_ADDRESS_CONVENTIONS:
        raise ValueError(f"Unknown address convention: {address_convention!r}")

    ir_regs: list[IRRegister] = []
    unresolved: list[dict[str, Any]] = []

    for idx, raw_row in enumerate(rows, start=1):
        if not any(v is not None and str(v).strip() != "" for v in raw_row.values()):
            continue

        raw_name = _pick_field(raw_row, "Name", "name")
        raw_addr = _pick_field(raw_row, "Info2", "Address", "address")
        raw_fc = _pick_field(
            raw_row, "Info1", "RegisterType", "registertype", "Function", "FunctionCode", "FC"
        )
        raw_type = _pick_field(raw_row, "Info3", "Type", "type", default="U16")
        raw_tag = _pick_field(raw_row, "Tag", "tag")
        raw_factor = _pick_field(raw_row, "CoefA", "Factor", "factor", default="1")
        raw_offset = _pick_field(raw_row, "CoefB", "Offset", "offset", default="0")
        raw_sf = _pick_field(raw_row, "ScaleFactor", "scalefactor", default="")
        raw_unit = _pick_field(raw_row, "Unit", "unit")
        raw_action = _pick_field(raw_row, "Action", "action")
        raw_access = _pick_field(raw_row, "ReadWrite", "Access", "access")
        info4 = _pick_field(raw_row, "Info4", "info4")
        sf_ref = _pick_field(raw_row, "ScaleFactorRef", "scale_factor_ref") or None

        if not raw_addr:
            unresolved.append({"row_index": idx, "reason": "missing_address", "row": dict(raw_row)})
            continue

        name = raw_name or f"Register_{raw_addr}"
        unit = raw_unit
        if extract_units_from_name and not unit:
            cleaned_name, extracted_unit = extract_embedded_unit(name)
            if extracted_unit:
                name = cleaned_name
                unit = extracted_unit
        if canonicalize_units and unit:
            unit = canonicalize_unit(unit)

        inferred_fc_str: str | None = None
        if address_convention != "none":
            _, inferred_fc_str = resolve_modicon_address_str(raw_addr, address_convention)
        fc_source = raw_fc or inferred_fc_str or "3"
        fc_errors: list[str] = []

        def _fc_diag(
            _line: int,
            code: str,
            _field: str,
            _msg: str,
            *,
            _errs: list[str] = fc_errors,
            **_kw: Any,
        ) -> None:
            if code == "UNKNOWN_REGISTER_TYPE":
                _errs.append(code)

        read_fc = int(determine_info1(fc_source, line_num=idx, record_fn=_fc_diag))
        if raw_fc and fc_errors:
            unresolved.append(
                {"row_index": idx, "reason": "invalid_function_code", "row": dict(raw_row)}
            )
            continue

        width = {"modicon5": 5, "modicon6": 6}.get(address_convention)
        if (
            inferred_fc_str
            and raw_fc
            and (width is None or len(raw_addr.partition("_")[0]) == width)
            and str(read_fc) != determine_info1(inferred_fc_str)
        ):
            unresolved.append(
                {"row_index": idx, "reason": "function_space_conflict", "row": dict(raw_row)}
            )
            continue

        raw_type_provided = bool(_pick_field(raw_row, "Info3", "Type", "type", default=""))
        if raw_type_provided and not validate_type(raw_type):
            unresolved.append({"row_index": idx, "reason": "invalid_type", "row": dict(raw_row)})
            continue

        base_type, endianness = _extract_endianness_and_base_type(raw_type, byte_order)
        try:
            addr_int, bit_off, bit_wid, byte_len = _parse_address_parts(
                raw_addr, base_type, address_convention
            )
        except (ValueError, IndexError):
            unresolved.append({"row_index": idx, "reason": "invalid_address", "row": dict(raw_row)})
            continue

        if base_type == "STRING" and byte_len is None:
            length_field = _pick_field(raw_row, "Length", "length")
            if length_field.isdigit() and int(length_field) > 0:
                byte_len = int(length_field)

        if base_type == "BITS" and bit_off is not None and bit_wid is not None:
            webdyn_addr_for_count = f"{addr_int}_{bit_off}_{bit_wid}"
        elif byte_len is not None:
            webdyn_addr_for_count = f"{addr_int}_{byte_len}"
        else:
            webdyn_addr_for_count = str(addr_int)

        webdyn_type_for_check = "STRING" if base_type.startswith("STR") else base_type
        if not validate_address(webdyn_addr_for_count, webdyn_type_for_check, strict=True):
            unresolved.append(
                {"row_index": idx, "reason": "address_out_of_bounds", "row": dict(raw_row)}
            )
            continue

        reg_count = max(1, get_register_count(base_type, webdyn_addr_for_count))

        factor_str = raw_factor
        offset_str = raw_offset
        if factor_str and not math.isfinite(parse_numeric(factor_str, default=math.nan)):
            parsed_expr = parse_scaling_expression(factor_str)
            if parsed_expr is not None:
                expr_gain, expr_offset = parsed_expr
                factor_str = str(expr_gain)
                if expr_offset != 0.0:
                    base_off = parse_numeric(offset_str, default=0.0)
                    offset_str = str(base_off + expr_offset)

        try:
            coef_a_s, coef_b_s = calculate_coefficients(
                factor_str, offset_str, raw_sf, reject_invalid=True
            )
            factor_val = float(coef_a_s)
            offset_val = float(coef_b_s)
        except ValueError:
            unresolved.append({"row_index": idx, "reason": "invalid_scaling", "row": dict(raw_row)})
            continue

        if factor_val == 0.0 or not math.isfinite(factor_val) or not math.isfinite(offset_val):
            unresolved.append(
                {"row_index": idx, "reason": "non_finite_scaling", "row": dict(raw_row)}
            )
            continue

        webdyn_action, role, disc_code, is_writable, write_fc = _infer_action_and_role(
            raw_action, read_fc, raw_tag, name, raw_access
        )
        if write_fc == 6 and reg_count > 1:
            write_fc = 16
        elif write_fc == 5 and reg_count > 1:
            write_fc = 15

        is_ocr = raw_row.get("is_ocr", False)
        review_flag = raw_row.get("needs_review", False)
        raw_conf = raw_row.get("extraction_confidence", 1.0)
        if (
            type(is_ocr) is not bool
            or type(review_flag) is not bool
            or type(raw_conf) not in (int, float)
            or not 0 <= raw_conf <= 1
        ):
            unresolved.append(
                {"row_index": idx, "reason": "invalid_review_metadata", "row": dict(raw_row)}
            )
            continue
        needs_review = is_ocr or review_flag
        conf_val = float(raw_conf)

        source_fact = SourceFact(
            document_sha256=str(raw_row.get("document_sha256", document_sha256) or ""),
            document_title=str(raw_row.get("document_title", document_title) or ""),
            source_format=str(raw_row.get("source_format", source_format) or ""),
            page_number=int(raw_row["page_number"]) if raw_row.get("page_number") else None,
            sheet_name=str(raw_row["sheet_name"]) if raw_row.get("sheet_name") else None,
            table_index=int(raw_row["table_index"])
            if raw_row.get("table_index") is not None
            else None,
            cell_range=str(raw_row["cell_range"]) if raw_row.get("cell_range") else None,
            raw_address=str(
                raw_row.get("raw_address") if raw_row.get("raw_address") is not None else raw_addr
            ),
            raw_type=str(
                raw_row.get("raw_type") if raw_row.get("raw_type") is not None else raw_type
            ),
            raw_fc=str(raw_row.get("raw_fc") if raw_row.get("raw_fc") is not None else raw_fc),
            raw_scaling=str(
                raw_row.get("raw_scaling")
                if raw_row.get("raw_scaling") is not None
                else (raw_sf or raw_factor)
            ),
            raw_unit=str(
                raw_row.get("raw_unit") if raw_row.get("raw_unit") is not None else raw_unit
            ),
            raw_access=str(
                raw_row.get("raw_access")
                if raw_row.get("raw_access") is not None
                else (raw_access or raw_action)
            ),
            raw_text_snippet=str(raw_row.get("raw_text_snippet", "") or ""),
            extraction_confidence=conf_val,
            is_ocr=is_ocr,
            needs_review=needs_review,
        )

        tag_attr = (
            TagAttribution(tag=raw_tag, confidence=1.0, evidence="row_tag", source_rule="explicit")
            if raw_tag
            else None
        )
        disposition: IRDisposition = "REVIEW_REQUIRED" if needs_review else "VALIDATED"

        ir_regs.append(
            IRRegister(
                id=f"reg_{idx}_{read_fc}_{addr_int}",
                name=name,
                address=addr_int,
                address_convention_applied=address_convention,  # type: ignore[arg-type]
                register_space=FC_TO_SPACE[read_fc],
                read_fc=read_fc,
                write_fc=write_fc,
                data_type=base_type,
                endianness=endianness,
                register_count=reg_count,
                bit_offset=bit_off,
                bit_width=bit_wid,
                byte_length=byte_len,
                factor=factor_val,
                offset=offset_val,
                scale_factor_ref=sf_ref,
                unit=unit,
                webdyn_action=webdyn_action,
                discovery_role=role,
                discovery_action_code=disc_code,
                is_writable=is_writable,
                is_optional=(webdyn_action == "0"),
                info4=info4,
                tag_attribution=tag_attr,
                disposition=disposition,
                source_fact=source_fact,
            )
        )

    return IRModel(
        ir_schema_version=IR_SCHEMA_VERSION,
        manufacturer=manufacturer or "Manufacturer",
        model=model or "Model",
        category=category or "Inverter",
        protocol=normalize_protocol(protocol),
        forced_write=forced_write,
        transport=transport,
        registers=ir_regs,
        unresolved_rows=unresolved,
    )


def _source_row_identity(src: Mapping[str, Any], address_convention: str) -> tuple[str, str, str]:
    """Compute (fc, address, name) identity key for aligning a source row to compiled CSV rows."""
    if "_compiled_fc" in src and "_compiled_addr" in src and "_compiled_name" in src:
        return (
            str(src["_compiled_fc"]).strip(),
            str(src["_compiled_addr"]).strip(),
            str(src["_compiled_name"]).strip(),
        )
    raw_fc = _pick_field(
        src, "Info1", "RegisterType", "registertype", "Function", "FunctionCode", "FC"
    )
    raw_addr = _pick_field(src, "Info2", "Address", "address")
    raw_name = _pick_field(src, "Name", "name")
    if address_convention != "none" and raw_addr:
        resolved_addr, inferred_fc = resolve_modicon_address_str(raw_addr, address_convention)
        addr_work = resolved_addr
        if not raw_fc and inferred_fc:
            raw_fc = inferred_fc
    else:
        addr_work = raw_addr
    fc_norm = str(determine_info1(raw_fc)) if raw_fc else "3"
    if addr_work and "_" not in addr_work:
        try:
            addr_work = normalize_address_val(addr_work)
        except ValueError:
            addr_work = addr_work.strip()
    else:
        addr_work = addr_work.strip()
    return fc_norm, addr_work, raw_name


def ir_from_csv_text(
    csv_text: str,
    *,
    source_rows: Iterable[Mapping[str, Any]] | None = None,
    scorecard: dict[str, Any] | None = None,
    address_convention: AddressConvention = "none",
    address_convention_provenance: AddressConvention | None = None,
    transport: str = "Modbus",
    sunspec_base_address: int | None = None,
) -> IRModel:
    """Parse compiled 11-column WebdynSunPM CSV text into an IRModel."""
    reader = csv.reader(io.StringIO(csv_text.lstrip("\ufeff"), newline=""), delimiter=";")
    rows = [r for r in reader if r and any(r)]
    if not rows or len(rows[0]) < 4:
        raise ValueError("Invalid WebdynSunPM CSV header")
    header = rows[0]
    protocol = normalize_protocol(header[0])
    category = header[1].strip() or "Inverter"
    manufacturer = header[2].strip() or "Manufacturer"
    model = header[3].strip() or "Model"
    forced_write = header[4].strip() if len(header) > 4 else ""

    source_list = list(source_rows) if source_rows is not None else []
    conv_for_src = address_convention_provenance or address_convention
    exact_queues: defaultdict[tuple[str, str, str], deque[int]] = defaultdict(deque)
    ci_queues: defaultdict[tuple[str, str, str], deque[int]] = defaultdict(deque)
    for s_idx, src in enumerate(source_list):
        s_fc, s_addr, s_name = _source_row_identity(src, conv_for_src)
        exact_queues[(s_fc, s_addr, s_name)].append(s_idx)
        ci_queues[(s_fc, s_addr, s_name.casefold())].append(s_idx)
        if "_compiled_addr" not in src and "_" not in s_addr:
            s_type = _pick_field(src, "Info3", "Type", "type").upper()
            if s_type in {"BITS", "BIT", "BITMAP", "BOOL", "BOOLEAN"}:
                exact_queues[(s_fc, f"{s_addr}_0_16", s_name)].append(s_idx)
                ci_queues[(s_fc, f"{s_addr}_0_16", s_name.casefold())].append(s_idx)

    consumed: set[int] = set()

    def _pop_next(queue: deque[int]) -> int | None:
        while queue:
            cand = queue.popleft()
            if cand not in consumed:
                consumed.add(cand)
                return cand
        return None

    dict_rows: list[dict[str, Any]] = []
    for r in rows[1:]:
        if len(r) < 11:
            continue
        row_fc = r[1].strip()
        row_addr = r[2].strip()
        row_name = r[5].strip()
        item: dict[str, Any] = {
            "Info1": row_fc,
            "Info2": row_addr,
            "Info3": r[3],
            "Info4": r[4],
            "Name": row_name,
            "Tag": r[6],
            "CoefA": r[7],
            "CoefB": r[8],
            "Unit": r[9],
            "Action": r[10],
        }
        match_idx = _pop_next(exact_queues[(row_fc, row_addr, row_name)])
        if match_idx is None:
            match_idx = _pop_next(ci_queues[(row_fc, row_addr, row_name.casefold())])
        if match_idx is not None:
            src = source_list[match_idx]
            for extra_key in (
                "page_number",
                "sheet_name",
                "table_index",
                "cell_range",
                "document_sha256",
                "document_title",
                "source_format",
                "is_ocr",
                "needs_review",
                "extraction_confidence",
                "raw_text_snippet",
                "raw_address",
                "raw_type",
                "raw_fc",
                "raw_scaling",
                "raw_unit",
                "raw_access",
            ):
                if extra_key in src and src[extra_key] is not None:
                    item[extra_key] = src[extra_key]
            raw_addr_s = _pick_field(src, "Info2", "Address", "address")
            if raw_addr_s:
                item.setdefault("raw_address", raw_addr_s)
            raw_type_s = _pick_field(src, "Info3", "Type", "type")
            if raw_type_s:
                item.setdefault("raw_type", raw_type_s)
            raw_fc_s = _pick_field(
                src, "Info1", "RegisterType", "registertype", "Function", "FunctionCode", "FC"
            )
            if raw_fc_s:
                item.setdefault("raw_fc", raw_fc_s)
            raw_scale_s = _pick_field(src, "ScaleFactor", "scalefactor") or _pick_field(
                src, "CoefA", "Factor", "factor"
            )
            if raw_scale_s:
                item.setdefault("raw_scaling", raw_scale_s)
            raw_unit_s = _pick_field(src, "Unit", "unit")
            if raw_unit_s:
                item.setdefault("raw_unit", raw_unit_s)
            raw_acc_s = _pick_field(src, "ReadWrite", "Access", "access", "Action", "action")
            if raw_acc_s:
                item.setdefault("raw_access", raw_acc_s)
        dict_rows.append(item)

    ir = ir_from_extracted_rows(
        dict_rows,
        manufacturer=manufacturer,
        model=model,
        category=category,
        protocol=protocol,
        forced_write=forced_write,
        transport=transport,
        address_convention=address_convention,
        canonicalize_units=False,
        extract_units_from_name=False,
        source_format="webdyn_csv",
    )
    if address_convention_provenance is not None:
        ir.registers = [
            reg.model_copy(update={"address_convention_applied": address_convention_provenance})
            for reg in ir.registers
        ]
    ir.quality_scorecard = scorecard
    ir.sunspec_base_address = sunspec_base_address
    return ir
